#!/usr/bin/env python3
"""Render high-DPI Huawei-style matplotlib charts and clean vector cover visual for READ PPTX."""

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


def render_cover_visual() -> None:
    """Strictly text-free Huawei editorial vector illustration: reverse TTS likelihood & locality spikes."""
    fig, ax = plt.subplots(figsize=(6.4, 4.8), dpi=300, facecolor=BG_WHITE)
    ax.set_facecolor(BG_WHITE)
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 7.5)
    ax.axis("off")

    # Subtle dot matrix backdrop
    for gx in np.linspace(0.6, 9.4, 15):
        for gy in np.linspace(0.9, 6.6, 10):
            ax.scatter([gx], [gy], s=4, color="#ECEFF3", zorder=0)

    # Top lane: Candidate hypothesis tokens (clean abstract horizontal pills)
    token_xs = [0.85, 1.85, 2.95, 4.20, 5.20, 6.30, 7.50, 8.45]
    token_ws = [0.82, 0.90, 1.05, 0.80, 0.92, 0.98, 0.78, 0.85]
    err_idx = {2, 6}
    for i, (tx, tw) in enumerate(zip(token_xs, token_ws)):
        is_err = i in err_idx
        fc = RED_PALE if is_err else "#F5F7FA"
        ec = RED if is_err else NAVY_MID
        lw = 1.6 if is_err else 1.0
        box = FancyBboxPatch((tx, 5.35), tw, 0.48,
                             boxstyle="round,pad=0.02,rounding_size=0.10",
                             facecolor=fc, edgecolor=ec, linewidth=lw, zorder=3)
        ax.add_patch(box)
        bar_col = RED if is_err else NAVY
        ax.plot([tx + 0.14, tx + tw - 0.14], [5.59, 5.59], color=bar_col, lw=2.3, solid_capstyle="round", zorder=4)

    # Middle: Reverse Attention-Alignment Beams (monotonic diagonal curves)
    rng_t = np.linspace(0.9, 9.2, 8)
    for i, (tx, tw) in enumerate(zip(token_xs, token_ws)):
        cx_top = tx + tw / 2
        cx_bot = rng_t[i]
        is_err = i in err_idx
        ys = np.linspace(3.55, 5.32, 60)
        s = (ys - 3.55) / (5.32 - 3.55)
        xs = cx_bot + (cx_top - cx_bot) * (3 * s**2 - 2 * s**3)
        ax.plot(xs, ys, color=RED if is_err else "#CBD5E1",
                lw=2.1 if is_err else 1.15, alpha=0.9 if is_err else 0.75, zorder=2)
        if is_err:
            ax.scatter([cx_top], [5.32], s=38, color=RED, zorder=5)
            ax.scatter([cx_bot], [3.55], s=42, facecolor=BG_WHITE, edgecolor=RED, linewidth=2.0, zorder=5)

    # Lower band: Acoustic Discrepancy NLL curve with sharp localized spikes
    xw = np.linspace(0.65, 9.40, 700)
    baseline = 1.65 + 0.12 * np.sin(2.8 * xw) + 0.08 * np.cos(6.1 * xw)
    spike1 = 1.80 * np.exp(-((xw - 3.27) / 0.30) ** 2)
    spike2 = 1.48 * np.exp(-((xw - 8.01) / 0.28) ** 2)
    nll_y = baseline + spike1 + spike2

    # Subtle shaded baseline area
    ax.fill_between(xw, 1.35, nll_y, color=NAVY_PALE, alpha=0.65, zorder=1)
    # Highlight localized error peaks in pale red
    m1 = (xw > 2.65) & (xw < 3.90)
    m2 = (xw > 7.40) & (xw < 8.60)
    ax.fill_between(xw[m1], 1.35, nll_y[m1], color=RED_PALE, alpha=0.95, zorder=2)
    ax.fill_between(xw[m2], 1.35, nll_y[m2], color=RED_PALE, alpha=0.95, zorder=2)
    ax.plot(xw, nll_y, color=NAVY, lw=2.1, zorder=4)
    ax.plot(xw[m1], nll_y[m1], color=RED, lw=2.5, zorder=5)
    ax.plot(xw[m2], nll_y[m2], color=RED, lw=2.5, zorder=5)

    # Peak markers
    for px, py in [(3.27, 1.65 + 0.12 * np.sin(2.8 * 3.27) + 0.08 * np.cos(6.1 * 3.27) + 1.80),
                   (8.01, 1.65 + 0.12 * np.sin(2.8 * 8.01) + 0.08 * np.cos(6.1 * 8.01) + 1.48)]:
        ax.scatter([px], [py], s=95, facecolor=BG_WHITE, edgecolor=RED, linewidth=2.2, zorder=6)
        ax.scatter([px], [py], s=24, color=RED, zorder=7)

    # Horizontal acoustic reference baseline + waveform ticks
    ax.plot([0.65, 9.40], [1.35, 1.35], color=GRAY_LIGHT, lw=1.0, zorder=2)
    t_bars = np.linspace(0.75, 9.30, 56)
    amp_bars = 0.20 + 0.34 * np.abs(np.sin(0.95 * t_bars)) * np.abs(np.cos(0.37 * t_bars + 0.4))
    for xb, ab in zip(t_bars, amp_bars):
        is_err_bar = (2.80 < xb < 3.72) or (7.55 < xb < 8.45)
        ax.plot([xb, xb], [0.95 - ab * 0.65, 0.95 + ab * 0.65],
                color=RED if is_err_bar else "#94A3B8", lw=2.2, solid_capstyle="round", zorder=3)

    # Central horizontal glass frame separating tokens and NLL signal
    sep = FancyBboxPatch((0.60, 4.18), 8.85, 0.56,
                         boxstyle="round,pad=0.01,rounding_size=0.08",
                         facecolor="#FFFFFF", edgecolor="#DCE3EC", linewidth=1.0, alpha=0.72, zorder=1)
    ax.add_patch(sep)
    # Stylized matrix diagonal cells inside glass band
    for k in range(16):
        cx = 0.95 + k * 0.53
        cy = 4.46
        alpha_c = 0.85 if k in (4, 5, 12, 13) else 0.35
        col_c = RED if k in (4, 5, 12, 13) else NAVY_MID
        rect = patches.Rectangle((cx - 0.14, cy - 0.12), 0.28, 0.24,
                                 facecolor=col_c, edgecolor="none", alpha=alpha_c, zorder=2)
        ax.add_patch(rect)

    fig.tight_layout(pad=0.08)
    out = OUT_DIR / "cover_read_visual.png"
    fig.savefig(out, dpi=300, facecolor=BG_WHITE, bbox_inches="tight", pad_inches=0.05)
    plt.close(fig)
    print(f"[OK] Saved {out.name}")


def render_nbest_rescoring() -> None:
    """Table 1: Whisper large-v3 top-5 N-Best rescoring with READ vs Top-1 and Oracle."""
    datasets = ["LS-clean", "LS-other", "VCTK-noisy", "ASRU*", "TEDLIUM3", "SPGI-val", "SWBD", "TALCS*"]
    top1 = [2.06, 3.66, 7.41, 9.96, 4.22, 4.24, 15.02, 18.94]
    read = [1.91, 3.48, 7.19, 9.67, 3.40, 3.33, 11.93, 14.98]
    oracle = [1.15, 2.15, 6.14, 6.20, 2.71, 2.15, 10.51, 13.07]
    rel = [-7.28, -4.92, -2.97, -2.91, -19.43, -21.46, -20.57, -20.91]

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(6.9, 4.25), dpi=300,
                                   gridspec_kw={"height_ratios": [2.25, 1.15], "hspace": 0.34},
                                   facecolor=BG_WHITE)
    x = np.arange(len(datasets))
    w = 0.25

    ax1.set_facecolor(BG_WHITE)
    b1 = ax1.bar(x - w, top1, width=w, color="#B8C4D4", edgecolor="none", label="Top-1 原始输出", zorder=3)
    b2 = ax1.bar(x, read, width=w, color=RED, edgecolor="none", label="READ 句级重打分", zorder=3)
    b3 = ax1.bar(x + w, oracle, width=w, color=NAVY, edgecolor="none", label="Oracle 上限", zorder=3)

    for rect in b2:
        hv = rect.get_height()
        ax1.text(rect.get_x() + rect.get_width() / 2, hv + 0.35, f"{hv:.2f}",
                 ha="center", va="bottom", fontsize=6.6, fontweight="bold", color=RED_DARK)

    ax1.set_ylabel("WER / MER (%) ↓", fontsize=8.5, color=TEXT_DARK, fontweight="bold")
    ax1.set_xticks(x)
    ax1.set_xticklabels(datasets, fontsize=7.6, color=TEXT_DARK)
    ax1.set_ylim(0, 22.8)
    ax1.grid(axis="y", color=GRID, lw=0.7, zorder=0)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.spines["left"].set_color(GRAY_LIGHT)
    ax1.spines["bottom"].set_color(GRAY_LIGHT)
    ax1.tick_params(axis="y", labelsize=7.5, colors=TEXT_SUB)
    ax1.legend(loc="upper left", frameon=True, facecolor=BG_WHITE, edgecolor=GRID, fontsize=7.5, ncol=3)
    ax1.set_title("Whisper large-v3 Top-5 候选：全 8 库均稳定超越 Top-1（*为中英混语 MER）",
                  fontsize=9.2, fontweight="bold", color=TEXT_DARK, pad=8, loc="left")

    # Bottom panel: Relative error rate reduction (%)
    ax2.set_facecolor(BG_WHITE)
    colors_r = [RED if v <= -15 else NAVY_MID for v in rel]
    bars_r = ax2.bar(x, rel, width=0.52, color=colors_r, zorder=3)
    ax2.axhline(0, color=GRAY_DARK, lw=0.8, zorder=2)
    for rect, v in zip(bars_r, rel):
        ax2.text(rect.get_x() + rect.get_width() / 2, v - 0.9, f"{v:.1f}%",
                 ha="center", va="top", fontsize=6.8, fontweight="bold",
                 color=RED_DARK if v <= -15 else NAVY)
    ax2.set_ylim(-27.5, 2.0)
    ax2.set_ylabel("相对降幅 (%)", fontsize=8.0, color=TEXT_DARK, fontweight="bold")
    ax2.set_xticks(x)
    ax2.set_xticklabels(datasets, fontsize=7.6, color=TEXT_DARK)
    ax2.grid(axis="y", color=GRID, lw=0.6, zorder=0)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    ax2.spines["left"].set_color(GRAY_LIGHT)
    ax2.spines["bottom"].set_color(GRAY_LIGHT)
    ax2.tick_params(axis="y", labelsize=7.2, colors=TEXT_SUB)

    fig.subplots_adjust(left=0.09, right=0.98, top=0.91, bottom=0.10)
    out = OUT_DIR / "chart_nbest_rescoring.png"
    fig.savefig(out, dpi=300, facecolor=BG_WHITE)
    plt.close(fig)
    print(f"[OK] Saved {out.name}")


def render_syscomb_clean() -> None:
    """Table 2: Clean heterogeneous 4-system combination (Best Single vs ROVER vs READ-Seg vs R+.)."""
    datasets = ["LS-clean", "LS-other", "VCTK-n", "ASRU*", "TALCS*", "SWBD", "TED3", "SPGI-val"]
    best_single = [1.67, 3.45, 2.47, 8.00, 9.21, 5.16, 3.37, 2.76]
    rover = [1.51, 3.18, 1.84, 9.04, 20.84, 10.36, 3.85, 3.15]
    seg = [1.66, 3.35, 2.18, 7.27, 8.22, 5.53, 3.34, 3.01]
    r_plus = [1.49, 2.97, 1.52, 7.60, 16.55, 8.65, 3.71, 2.80]

    fig, ax = plt.subplots(figsize=(6.0, 3.9), dpi=300, facecolor=BG_WHITE)
    ax.set_facecolor(BG_WHITE)
    x = np.arange(len(datasets))
    w = 0.20

    ax.bar(x - 1.5 * w, best_single, w, color="#C2CBD6", label="最优单系统", zorder=3)
    ax.bar(x - 0.5 * w, rover, w, color="#7D8CA0", label="ROVER 基线", zorder=3)
    b_seg = ax.bar(x + 0.5 * w, seg, w, color=RED, label="READ-Seg", zorder=3)
    b_rp = ax.bar(x + 1.5 * w, r_plus, w, color=NAVY, label="R+. (ROVER+Seg)", zorder=3)

    # Annotate standout wins on TALCS & ASRU & LS-other
    ax.annotate("20.84\n(崩盘)", xy=(4 - 0.5 * w, 20.84), xytext=(4 - 0.5 * w, 21.8),
                ha="center", fontsize=6.1, color="#4A5568", fontweight="bold")
    ax.annotate("8.22", xy=(4 + 0.5 * w, 8.22), xytext=(4 + 0.5 * w, 10.6),
                ha="center", fontsize=6.3, color=RED_DARK, fontweight="bold",
                arrowprops=dict(arrowstyle="-", color=RED, lw=0.6))
    ax.annotate("7.27", xy=(3 + 0.5 * w, 7.27), xytext=(3 + 0.5 * w, 10.1),
                ha="center", fontsize=6.2, color=RED_DARK, fontweight="bold",
                arrowprops=dict(arrowstyle="-", color=RED, lw=0.6))
    ax.annotate("1.49", xy=(0 + 1.5 * w, 1.49), xytext=(0 + 1.5 * w, 2.3),
                ha="center", fontsize=6.0, color=NAVY, fontweight="bold")
    ax.annotate("1.52", xy=(2 + 1.5 * w, 1.52), xytext=(2 + 1.5 * w, 2.35),
                ha="center", fontsize=6.0, color=NAVY, fontweight="bold")

    ax.set_xticks(x)
    ax.set_xticklabels(datasets, fontsize=7.6, color=TEXT_DARK)
    ax.set_ylabel("WER / MER (%) ↓", fontsize=8.3, color=TEXT_DARK, fontweight="bold")
    ax.set_ylim(0, 25.5)
    ax.grid(axis="y", color=GRID, lw=0.7, zorder=0)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color(GRAY_LIGHT)
    ax.spines["bottom"].set_color(GRAY_LIGHT)
    ax.tick_params(axis="y", labelsize=7.4, colors=TEXT_SUB)
    ax.legend(loc="upper left", frameon=True, facecolor=BG_WHITE, edgecolor=GRID, fontsize=7.1, ncol=2)
    ax.set_title("Table 2 · 清洁场景 4 异构系统融合（*混语 MER）",
                 fontsize=9.1, fontweight="bold", color=TEXT_DARK, pad=8, loc="left")

    fig.subplots_adjust(left=0.10, right=0.98, top=0.89, bottom=0.11)
    out = OUT_DIR / "chart_syscomb_clean.png"
    fig.savefig(out, dpi=300, facecolor=BG_WHITE)
    plt.close(fig)
    print(f"[OK] Saved {out.name}")


def render_noisy_robustness() -> None:
    """Table 3: Noisy system combination — 0 dB full comparison + SNR degradation trend on LS-clean & TALCS."""
    datasets = ["LS-c", "LS-o", "VCTK", "ASRU*", "TALCS*", "SWBD", "TED3", "SPGI"]
    best_0 = [6.81, 17.17, 13.28, 19.78, 41.63, 23.10, 7.98, 11.69]
    rover_0 = [11.53, 21.96, 17.65, 21.86, 46.31, 27.90, 14.31, 18.11]
    ours_0 = [4.87, 16.15, 12.77, 17.51, 30.03, 21.79, 7.74, 11.26]

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(6.0, 3.9), dpi=300,
                                   gridspec_kw={"height_ratios": [1.85, 1.15], "hspace": 0.44},
                                   facecolor=BG_WHITE)
    x = np.arange(len(datasets))
    w = 0.25

    ax1.set_facecolor(BG_WHITE)
    ax1.bar(x - w, best_0, w, color="#C2CBD6", label="最优单系统 (0 dB)", zorder=3)
    ax1.bar(x, rover_0, w, color="#7D8CA0", label="ROVER (0 dB)", zorder=3)
    b_o = ax1.bar(x + w, ours_0, w, color=RED, label="READ-Seg (0 dB)", zorder=3)

    for rect, bv in zip(b_o, best_0):
        ov = rect.get_height()
        ax1.text(rect.get_x() + rect.get_width() / 2, ov + 0.9, f"{ov:.1f}",
                 ha="center", va="bottom", fontsize=6.0, fontweight="bold", color=RED_DARK)

    ax1.set_xticks(x)
    ax1.set_xticklabels(datasets, fontsize=7.5, color=TEXT_DARK)
    ax1.set_ylabel("WER / MER (%) ↓", fontsize=8.0, color=TEXT_DARK, fontweight="bold")
    ax1.set_ylim(0, 52.5)
    ax1.grid(axis="y", color=GRID, lw=0.65, zorder=0)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.spines["left"].set_color(GRAY_LIGHT)
    ax1.spines["bottom"].set_color(GRAY_LIGHT)
    ax1.tick_params(axis="y", labelsize=7.2, colors=TEXT_SUB)
    ax1.legend(loc="upper left", frameon=True, facecolor=BG_WHITE, edgecolor=GRID, fontsize=6.8, ncol=3)
    ax1.set_title("Table 3 · 0 dB 强噪声：READ-Seg 全 8 库反超单系统与 ROVER",
                  fontsize=8.9, fontweight="bold", color=TEXT_DARK, pad=7, loc="left")

    # Bottom panel: Relative gain of READ-Seg vs Best Single across SNR 20 -> 10 -> 0 dB
    snrs = ["20 dB", "10 dB", "0 dB"]
    xs = np.arange(3)
    talcs_best = [11.95, 22.84, 41.63]
    talcs_ours = [10.09, 13.70, 30.03]
    tl_diff_o = [(o - b) / b * 100 for o, b in zip(talcs_ours, talcs_best)]
    # Average over all 8 datasets
    all_b = np.array([[1.78, 4.06, 2.03, 8.38, 11.95, 6.26, 3.37, 3.65],
                      [2.28, 5.37, 2.71, 9.60, 22.84, 11.21, 3.65, 4.11],
                      [6.81, 17.17, 13.28, 19.78, 41.63, 23.10, 7.98, 11.69]])
    all_o = np.array([[1.73, 3.98, 2.20, 7.44, 10.09, 6.36, 3.27, 3.43],
                      [2.14, 5.12, 2.68, 8.28, 13.70, 9.71, 4.15, 4.06],
                      [4.87, 16.15, 12.77, 17.51, 30.03, 21.79, 7.74, 11.26]])
    all_r = np.array([[1.62, 3.65, 2.09, 9.60, 23.27, 10.30, 3.95, 3.59],
                      [2.00, 4.87, 3.40, 10.65, 29.08, 12.62, 4.41, 4.70],
                      [11.53, 21.96, 17.65, 21.86, 46.31, 27.90, 14.31, 18.11]])
    avg_o = ((all_o - all_b) / all_b * 100).mean(axis=1)
    avg_r = ((all_r - all_b) / all_b * 100).mean(axis=1)

    ax2.set_facecolor(BG_WHITE)
    ax2.axhline(0, color=GRAY_DARK, lw=0.8, ls="--", zorder=2)
    ax2.plot(xs, avg_r, marker="s", color="#7D8CA0", lw=1.8, ms=4.5, label="ROVER 相对最优单系统(%)", zorder=3)
    ax2.plot(xs, avg_o, marker="o", color=RED, lw=2.0, ms=5.0, label="READ-Seg 相对最优单系统(%)", zorder=4)
    ax2.plot(xs, tl_diff_o, marker="^", color=NAVY, lw=1.4, ls=":", ms=4.5, label="TALCS (READ-Seg)", zorder=4)

    for i in range(3):
        ax2.text(i, avg_r[i] + 4.0, f"{avg_r[i]:+.1f}%", ha="center", va="bottom", fontsize=6.2, color="#4A5568", fontweight="bold")
        dy_o = 4.2 if i == 0 else -5.2
        va_o = "bottom" if i == 0 else "top"
        ax2.text(i + (0.09 if i == 0 else 0), avg_o[i] + dy_o, f"{avg_o[i]:+.1f}%", ha="center", va=va_o, fontsize=6.2, color=RED_DARK, fontweight="bold")

    ax2.set_xticks(xs)
    ax2.set_xticklabels(snrs, fontsize=7.6, color=TEXT_DARK)
    ax2.set_ylabel("8 库均值 Δ%", fontsize=7.8, color=TEXT_DARK, fontweight="bold")
    ax2.set_ylim(-50, 50)
    ax2.grid(axis="y", color=GRID, lw=0.6, zorder=0)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    ax2.spines["left"].set_color(GRAY_LIGHT)
    ax2.spines["bottom"].set_color(GRAY_LIGHT)
    ax2.tick_params(axis="y", labelsize=7.0, colors=TEXT_SUB)
    ax2.legend(loc="upper left", frameon=True, facecolor=BG_WHITE, edgecolor=GRID, fontsize=6.2, ncol=3, bbox_to_anchor=(0, 1.18))

    fig.subplots_adjust(left=0.10, right=0.98, top=0.90, bottom=0.09)
    out = OUT_DIR / "chart_noisy_robustness.png"
    fig.savefig(out, dpi=300, facecolor=BG_WHITE)
    plt.close(fig)
    print(f"[OK] Saved {out.name}")


def main() -> None:
    render_cover_visual()
    render_nbest_rescoring()
    render_syscomb_clean()
    render_noisy_robustness()


if __name__ == "__main__":
    main()
