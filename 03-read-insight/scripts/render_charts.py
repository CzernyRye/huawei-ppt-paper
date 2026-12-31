#!/usr/bin/env python3
"""Render high-DPI plain-Chinese Huawei-style charts for READ PPTX (keeps cover visual intact)."""

from __future__ import annotations

from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np

plt.rcParams["font.sans-serif"] = ["Noto Sans CJK SC", "WenQuanYi Zen Hei", "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False

OUT_DIR = Path(__file__).resolve().parent.parent / "research" / "figures"
OUT_DIR.mkdir(parents=True, exist_ok=True)

RED = "#C7000B"
RED_DARK = "#9E0009"
NAVY = "#1F3A5F"
NAVY_MID = "#476589"
GRAY_DARK = "#595959"
GRAY_LIGHT = "#BFBFBF"
GRID = "#E6E6E6"
BG_WHITE = "#FFFFFF"
TEXT_DARK = "#262626"
TEXT_SUB = "#595959"


def render_nbest_rescoring() -> None:
    """Whisper large-v3 top-5 rescoring with READ vs default pick and theoretical limit."""
    datasets = ["LibriSpeech\n-clean", "LibriSpeech\n-other", "VCTK\n-noisy", "ASRU*", "TEDLIUM3", "SPGISpeech", "SWBD", "TALCS*"]
    top1 = [2.06, 3.66, 7.41, 9.96, 4.22, 4.24, 15.02, 18.94]
    read = [1.91, 3.48, 7.19, 9.67, 3.40, 3.33, 11.93, 14.98]
    oracle = [1.15, 2.15, 6.14, 6.20, 2.71, 2.15, 10.51, 13.07]
    rel = [-7.28, -4.92, -2.97, -2.91, -19.43, -21.46, -20.57, -20.91]

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(7.15, 4.35), dpi=300,
                                   gridspec_kw={"height_ratios": [2.25, 1.15], "hspace": 0.36},
                                   facecolor=BG_WHITE)
    x = np.arange(len(datasets))
    w = 0.25

    ax1.set_facecolor(BG_WHITE)
    ax1.bar(x - w, top1, width=w, color="#B8C4D4", edgecolor="none", label="默认第一候选", zorder=3)
    b2 = ax1.bar(x, read, width=w, color=RED, edgecolor="none", label="READ 反向听音重排", zorder=3)
    ax1.bar(x + w, oracle, width=w, color=NAVY, edgecolor="none", label="理论最好上限", zorder=3)

    for rect in b2:
        hv = rect.get_height()
        ax1.text(rect.get_x() + rect.get_width() / 2, hv + 0.35, f"{hv:.2f}",
                 ha="center", va="bottom", fontsize=6.5, fontweight="bold", color=RED_DARK)

    ax1.set_ylabel("词 / 混语错误率（%，越低越准）", fontsize=8.0, color=TEXT_DARK, fontweight="bold")
    ax1.set_xticks(x)
    ax1.set_xticklabels(datasets, fontsize=7.0, color=TEXT_DARK)
    ax1.set_ylim(0, 23.2)
    ax1.grid(axis="y", color=GRID, lw=0.7, zorder=0)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.spines["left"].set_color(GRAY_LIGHT)
    ax1.spines["bottom"].set_color(GRAY_LIGHT)
    ax1.tick_params(axis="y", labelsize=7.4, colors=TEXT_SUB)
    ax1.legend(loc="upper left", frameon=True, facecolor=BG_WHITE, edgecolor=GRID, fontsize=7.3, ncol=3)
    ax1.set_title("Whisper large-v3 前 5 候选重排：8 个测试集全部变准（* 为中英混语）",
                  fontsize=9.1, fontweight="bold", color=TEXT_DARK, pad=8, loc="left")

    ax2.set_facecolor(BG_WHITE)
    colors_r = [RED if v <= -15 else NAVY_MID for v in rel]
    bars_r = ax2.bar(x, rel, width=0.52, color=colors_r, zorder=3)
    ax2.axhline(0, color=GRAY_DARK, lw=0.8, zorder=2)
    for rect, v in zip(bars_r, rel):
        ax2.text(rect.get_x() + rect.get_width() / 2, v - 0.9, f"{v:.1f}%",
                 ha="center", va="top", fontsize=6.7, fontweight="bold",
                 color=RED_DARK if v <= -15 else NAVY)
    ax2.set_ylim(-27.8, 2.0)
    ax2.set_ylabel("相对降错幅度（%）", fontsize=7.8, color=TEXT_DARK, fontweight="bold")
    ax2.set_xticks(x)
    ax2.set_xticklabels(datasets, fontsize=7.0, color=TEXT_DARK)
    ax2.grid(axis="y", color=GRID, lw=0.6, zorder=0)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    ax2.spines["left"].set_color(GRAY_LIGHT)
    ax2.spines["bottom"].set_color(GRAY_LIGHT)
    ax2.tick_params(axis="y", labelsize=7.2, colors=TEXT_SUB)

    fig.subplots_adjust(left=0.095, right=0.98, top=0.91, bottom=0.115)
    out = OUT_DIR / "chart_nbest_rescoring.png"
    fig.savefig(out, dpi=300, facecolor=BG_WHITE)
    plt.close(fig)
    print(f"[OK] Saved {out.name}")


def render_syscomb_clean() -> None:
    """Clean heterogeneous 4-system combination."""
    datasets = ["LibriSpeech\n-clean", "LibriSpeech\n-other", "VCTK\n-noisy", "ASRU*", "TALCS*", "SWBD", "TEDLIUM3", "SPGISpeech"]
    best_single = [1.67, 3.45, 2.47, 8.00, 9.21, 5.16, 3.37, 2.76]
    rover = [1.51, 3.18, 1.84, 9.04, 20.84, 10.36, 3.85, 3.15]
    seg = [1.66, 3.35, 2.18, 7.27, 8.22, 5.53, 3.34, 3.01]
    r_plus = [1.49, 2.97, 1.52, 7.60, 16.55, 8.65, 3.71, 2.80]

    fig, ax = plt.subplots(figsize=(6.2, 4.0), dpi=300, facecolor=BG_WHITE)
    ax.set_facecolor(BG_WHITE)
    x = np.arange(len(datasets))
    w = 0.20

    ax.bar(x - 1.5 * w, best_single, w, color="#C2CBD6", label="最强单模型", zorder=3)
    ax.bar(x - 0.5 * w, rover, w, color="#7D8CA0", label="传统投票法", zorder=3)
    ax.bar(x + 0.5 * w, seg, w, color=RED, label="READ 片段拼接", zorder=3)
    ax.bar(x + 1.5 * w, r_plus, w, color=NAVY, label="投票+READ 联合", zorder=3)

    ax.annotate("20.84\n(崩盘)", xy=(4 - 0.5 * w, 20.84), xytext=(4 - 0.5 * w, 21.8),
                ha="center", fontsize=6.1, color="#4A5568", fontweight="bold")
    ax.annotate("8.22", xy=(4 + 0.5 * w, 8.22), xytext=(4 + 0.55 * w, 12.6),
                ha="center", fontsize=6.3, color=RED_DARK, fontweight="bold",
                bbox=dict(boxstyle="round,pad=0.12", facecolor=BG_WHITE, edgecolor="none", alpha=0.85),
                arrowprops=dict(arrowstyle="-", color=RED, lw=0.7))
    ax.annotate("7.27", xy=(3 + 0.5 * w, 7.27), xytext=(3 + 0.5 * w, 10.2),
                ha="center", fontsize=6.2, color=RED_DARK, fontweight="bold",
                arrowprops=dict(arrowstyle="-", color=RED, lw=0.6))
    ax.annotate("1.49", xy=(0 + 1.5 * w, 1.49), xytext=(0 + 1.5 * w, 2.3),
                ha="center", fontsize=6.0, color=NAVY, fontweight="bold")
    ax.annotate("1.52", xy=(2 + 1.5 * w, 1.52), xytext=(2 + 1.5 * w, 2.4),
                ha="center", fontsize=6.0, color=NAVY, fontweight="bold")

    ax.set_xticks(x)
    ax.set_xticklabels(datasets, fontsize=6.8, color=TEXT_DARK)
    ax.set_ylabel("词 / 混语错误率（%，越低越准）", fontsize=8.0, color=TEXT_DARK, fontweight="bold")
    ax.set_ylim(0, 26.2)
    ax.grid(axis="y", color=GRID, lw=0.7, zorder=0)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color(GRAY_LIGHT)
    ax.spines["bottom"].set_color(GRAY_LIGHT)
    ax.tick_params(axis="y", labelsize=7.4, colors=TEXT_SUB)
    ax.legend(loc="upper left", frameon=True, facecolor=BG_WHITE, edgecolor=GRID, fontsize=6.9, ncol=2)
    ax.set_title("干净场景四模型合作对比：传统投票在混语崩盘，READ 稳健提分",
                 fontsize=8.6, fontweight="bold", color=TEXT_DARK, pad=8, loc="left")

    fig.subplots_adjust(left=0.105, right=0.98, top=0.89, bottom=0.13)
    out = OUT_DIR / "chart_syscomb_clean.png"
    fig.savefig(out, dpi=300, facecolor=BG_WHITE)
    plt.close(fig)
    print(f"[OK] Saved {out.name}")


def render_noisy_robustness() -> None:
    """Noisy system combination: 0 dB full comparison + degradation trend across noise levels."""
    datasets = ["Libri\n-clean", "Libri\n-other", "VCTK", "ASRU*", "TALCS*", "SWBD", "TED3", "SPGI"]
    best_0 = [6.81, 17.17, 13.28, 19.78, 41.63, 23.10, 7.98, 11.69]
    rover_0 = [11.53, 21.96, 17.65, 21.86, 46.31, 27.90, 14.31, 18.11]
    ours_0 = [4.87, 16.15, 12.77, 17.51, 30.03, 21.79, 7.74, 11.26]

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(6.2, 4.0), dpi=300,
                                   gridspec_kw={"height_ratios": [1.85, 1.15], "hspace": 0.48},
                                   facecolor=BG_WHITE)
    x = np.arange(len(datasets))
    w = 0.25

    ax1.set_facecolor(BG_WHITE)
    ax1.bar(x - w, best_0, w, color="#C2CBD6", label="最强单模型", zorder=3)
    ax1.bar(x, rover_0, w, color="#7D8CA0", label="传统投票法", zorder=3)
    b_o = ax1.bar(x + w, ours_0, w, color=RED, label="READ 片段拼接", zorder=3)

    for rect in b_o:
        ov = rect.get_height()
        ax1.text(rect.get_x() + rect.get_width() / 2, ov + 0.9, f"{ov:.1f}",
                 ha="center", va="bottom", fontsize=5.9, fontweight="bold", color=RED_DARK)

    ax1.set_xticks(x)
    ax1.set_xticklabels(datasets, fontsize=6.9, color=TEXT_DARK)
    ax1.set_ylabel("错误率（%，越低越准）", fontsize=7.8, color=TEXT_DARK, fontweight="bold")
    ax1.set_ylim(0, 53.5)
    ax1.grid(axis="y", color=GRID, lw=0.65, zorder=0)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.spines["left"].set_color(GRAY_LIGHT)
    ax1.spines["bottom"].set_color(GRAY_LIGHT)
    ax1.tick_params(axis="y", labelsize=7.1, colors=TEXT_SUB)
    ax1.legend(loc="upper left", frameon=True, facecolor=BG_WHITE, edgecolor=GRID, fontsize=6.7, ncol=3)
    ax1.set_title("极强噪声（0 分贝）：READ 片段拼接 8 个测试集全线反超",
                  fontsize=8.6, fontweight="bold", color=TEXT_DARK, pad=7, loc="left")

    snrs = ["轻噪 20 分贝", "中噪 10 分贝", "极吵 0 分贝"]
    xs = np.arange(3)
    talcs_best = [11.95, 22.84, 41.63]
    talcs_ours = [10.09, 13.70, 30.03]
    tl_diff_o = [(o - b) / b * 100 for o, b in zip(talcs_ours, talcs_best)]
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
    ax2.plot(xs, avg_r, marker="s", color="#7D8CA0", lw=1.8, ms=4.5, label="传统投票法相对最强单模型", zorder=3)
    ax2.plot(xs, avg_o, marker="o", color=RED, lw=2.0, ms=5.0, label="READ 片段拼接相对最强单模型", zorder=4)
    ax2.plot(xs, tl_diff_o, marker="^", color=NAVY, lw=1.4, ls=":", ms=4.5, label="TALCS（READ 拼接）", zorder=4)

    for i in range(3):
        ax2.text(i, avg_r[i] + 4.4, f"{avg_r[i]:+.1f}%", ha="center", va="bottom", fontsize=6.2, color="#4A5568", fontweight="bold")
        dy_o = 4.8
        va_o = "bottom"
        ax2.text(i + (0.09 if i == 0 else 0), avg_o[i] + dy_o, f"{avg_o[i]:+.1f}%", ha="center", va=va_o,
                 fontsize=6.2, color=RED_DARK, fontweight="bold",
                 bbox=dict(boxstyle="round,pad=0.06", facecolor=BG_WHITE, edgecolor="none", alpha=0.85))

    ax2.set_xticks(xs)
    ax2.set_xticklabels(snrs, fontsize=7.5, color=TEXT_DARK)
    ax2.set_ylabel("8 集平均变化（%）", fontsize=7.6, color=TEXT_DARK, fontweight="bold")
    ax2.set_ylim(-50, 52)
    ax2.grid(axis="y", color=GRID, lw=0.6, zorder=0)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    ax2.spines["left"].set_color(GRAY_LIGHT)
    ax2.spines["bottom"].set_color(GRAY_LIGHT)
    ax2.tick_params(axis="y", labelsize=7.0, colors=TEXT_SUB)
    ax2.legend(loc="upper center", frameon=True, facecolor=BG_WHITE, edgecolor=GRID, fontsize=5.9, ncol=3, bbox_to_anchor=(0.48, 1.24))

    fig.subplots_adjust(left=0.105, right=0.98, top=0.90, bottom=0.09)
    out = OUT_DIR / "chart_noisy_robustness.png"
    fig.savefig(out, dpi=300, facecolor=BG_WHITE)
    plt.close(fig)
    print(f"[OK] Saved {out.name}")


def main() -> None:
    render_nbest_rescoring()
    render_syscomb_clean()
    render_noisy_robustness()


if __name__ == "__main__":
    main()
