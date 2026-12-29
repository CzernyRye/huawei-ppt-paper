#!/usr/bin/env python3
"""Render high-DPI Huawei-style matplotlib analytical charts for SURE-Tagger PPTX."""

from __future__ import annotations

from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np

# Configure Chinese font
plt.rcParams["font.sans-serif"] = ["Noto Sans CJK SC", "WenQuanYi Zen Hei", "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False

OUT_DIR = Path(__file__).resolve().parent.parent / "research" / "figures"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Huawei editorial palette
RED = "#C7000B"
ROSE = "#DC5259"
NAVY = "#1F3A5F"
GRAY_DARK = "#595959"
GRAY_MID = "#8C8C8C"
GRAY_LIGHT = "#B0B0B0"
GRID = "#E6E6E6"
BG_WHITE = "#FFFFFF"
TEXT_DARK = "#262626"
TEXT_SUB = "#595959"


def render_finetune_1h() -> None:
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.6), dpi=300, facecolor=BG_WHITE)
    fig.subplots_adjust(wspace=0.28, left=0.075, right=0.98, top=0.80, bottom=0.22)

    # Panel A: Qwen3-ASR-1.7B (Table 3a)
    labels_q = ["Pool /\nSURE", "Eval. /\nSURE", "Random\n(随机)", "Pool /\nCaptioner", "Eval. /\nCaptioner"]
    means_q = [4.71, 4.96, 6.17, 6.17, 6.83]
    sds_q = [0.08, 0.27, 0.34, 1.02, 0.61]
    deltas_q = ["−14.3%", "−9.7%", "+12.3%", "+12.4%", "+24.4%"]
    colors_q = [RED, ROSE, GRAY_MID, GRAY_LIGHT, GRAY_DARK]
    base_q = 5.50

    x1 = np.arange(len(labels_q))
    bars1 = ax1.bar(
        x1, means_q, yerr=sds_q, capsize=4, width=0.60,
        color=colors_q, edgecolor="none", error_kw={"ecolor": "#333333", "lw": 1.1}
    )
    ax1.axhline(base_q, color=NAVY, linestyle="--", linewidth=1.4, zorder=4)
    ax1.text(len(x1) - 0.52, base_q + 0.14, f"未微调基线 {base_q:.2f}%", color=NAVY,
             fontsize=8.2, fontweight="bold", ha="right", va="bottom",
             bbox=dict(boxstyle="round,pad=0.18", facecolor="#F0F4F8", edgecolor="#C5D1DE", lw=0.6))

    for i, (m, sd, d) in enumerate(zip(means_q, sds_q, deltas_q)):
        is_sure = i < 2
        txt_color = RED if is_sure else "#404040"
        ax1.text(i, m + sd + 0.16, f"{m:.2f}%\n({d})", ha="center", va="bottom",
                 fontsize=7.8, fontweight="bold" if is_sure else "normal", color=txt_color, linespacing=1.18,
                 bbox=dict(boxstyle="round,pad=0.12", facecolor="#FFFFFF", edgecolor="none", alpha=0.88),
                 zorder=5)

    ax1.set_xticks(x1)
    ax1.set_xticklabels(labels_q, fontsize=8.5, color=TEXT_DARK)
    ax1.set_ylabel("综合错误率 WER/CER (%, ↓)", fontsize=9.2, color=TEXT_DARK, fontweight="bold")
    ax1.set_title("Qwen3-ASR-1.7B (表3a, 强基座)", fontsize=10.5, fontweight="bold", color="#111111", pad=12)
    ax1.set_ylim(0, 8.95)
    ax1.yaxis.grid(True, color=GRID, linewidth=0.7, linestyle="-")
    ax1.set_axisbelow(True)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.spines["left"].set_color("#BFBFBF")
    ax1.spines["bottom"].set_color("#BFBFBF")
    ax1.tick_params(axis="y", labelsize=8.3, colors=TEXT_SUB)

    # Panel B: Whisper-small (Table 27)
    labels_w = ["Eval. /\nSURE", "Pool /\nSURE", "Random\n(随机)", "Pool /\nCaptioner", "Eval. /\nCaptioner"]
    means_w = [31.65, 35.90, 33.94, 37.59, 37.63]
    sds_w = [1.58, 1.25, 4.18, 1.10, 3.12]
    deltas_w = ["−14.1%", "−2.6%", "−7.9%", "+2.0%", "+2.2%"]
    colors_w = [RED, ROSE, GRAY_MID, GRAY_LIGHT, GRAY_DARK]
    base_w = 36.84

    x2 = np.arange(len(labels_w))
    ax2.bar(
        x2, means_w, yerr=sds_w, capsize=4, width=0.60,
        color=colors_w, edgecolor="none", error_kw={"ecolor": "#333333", "lw": 1.1}
    )
    ax2.axhline(base_w, color=NAVY, linestyle="--", linewidth=1.4, zorder=4)
    ax2.text(len(x2) - 0.50, base_w + 0.55, f"未微调基线 {base_w:.2f}%", color=NAVY,
             fontsize=7.8, fontweight="bold", ha="right", va="bottom", zorder=6,
             bbox=dict(boxstyle="round,pad=0.16", facecolor="#F0F4F8", edgecolor="#C5D1DE", lw=0.6))

    for i, (m, sd, d) in enumerate(zip(means_w, sds_w, deltas_w)):
        is_sure = i < 2
        txt_color = RED if i == 0 else ("#9E1F24" if i == 1 else "#404040")
        ax2.text(i, m + sd + 0.72, f"{m:.2f}%\n({d})", ha="center", va="bottom",
                 fontsize=7.8, fontweight="bold" if is_sure else "normal", color=txt_color, linespacing=1.18,
                 bbox=dict(boxstyle="round,pad=0.12", facecolor="#FFFFFF", edgecolor="none", alpha=0.88),
                 zorder=5)

    ax2.set_xticks(x2)
    ax2.set_xticklabels(labels_w, fontsize=8.5, color=TEXT_DARK)
    ax2.set_ylabel("综合错误率 WER/CER (%, ↓)", fontsize=9.2, color=TEXT_DARK, fontweight="bold")
    ax2.set_title("Whisper-small (表27, 跨模型验证)", fontsize=10.5, fontweight="bold", color="#111111", pad=12)
    ax2.set_ylim(24, 45.8)
    ax2.yaxis.grid(True, color=GRID, linewidth=0.7, linestyle="-")
    ax2.set_axisbelow(True)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    ax2.spines["left"].set_color("#BFBFBF")
    ax2.spines["bottom"].set_color("#BFBFBF")
    ax2.tick_params(axis="y", labelsize=8.3, colors=TEXT_SUB)

    # Shared figure title & footnote
    fig.text(0.5, 0.945, "1 小时预算（B = 3,600 s）全参微调结果对比（3 个随机种子均值 ± SD）",
             ha="center", va="center", fontsize=11.8, fontweight="bold", color="#111111")
    fig.text(0.5, 0.04,
             "注：综合错误率汇总英文 WER 与中/泰文 CER（按参考单元微平均）；Δ 为相对未微调基线变化率；仅 SURE-Tagger 策略在 Qwen3-ASR 全部 3 种子稳定降错，Whisper 池内自评受弱基座噪声影响。",
             ha="center", va="center", fontsize=7.6, color=TEXT_SUB)

    out = OUT_DIR / "chart_finetune_1h.png"
    fig.savefig(out, dpi=300, facecolor=BG_WHITE)
    plt.close(fig)
    print(f"Saved {out.name}")


def render_null_ablation() -> None:
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.55), dpi=300, facecolor=BG_WHITE)
    fig.subplots_adjust(wspace=0.25, left=0.075, right=0.98, top=0.72, bottom=0.20)

    # Panel A: Table 12 Explicit null rates (%) on 650 real clips
    layers = ["L1\n词汇", "L2\n说话人", "L3\n时序", "L5\n声学", "D\n描述", "All\n29轴"]
    sure_null = [13.4, 5.5, 3.7, 0.0, 3.9, 5.6]
    omni_null = [25.6, 33.2, 41.5, 58.0, 14.6, 29.8]
    cap_null = [92.0, 83.3, 95.3, 88.7, 56.7, 78.3]

    x = np.arange(len(layers))
    w = 0.26
    ax1.bar(x - w, sure_null, width=w, color=RED, label="SURE-Tagger")
    ax1.bar(x, omni_null, width=w, color=NAVY, label="Qwen3-Omni-Flash")
    ax1.bar(x + w, cap_null, width=w, color=GRAY_LIGHT, label="Qwen-Omni-Captioner")

    for i in range(len(layers)):
        ax1.text(x[i] - w - 0.02, sure_null[i] + 2.0, f"{sure_null[i]:.1f}", ha="center", va="bottom",
                 fontsize=6.0, color=RED, fontweight="bold")
        ax1.text(x[i] + w, cap_null[i] + 2.0, f"{cap_null[i]:.1f}", ha="center", va="bottom",
                 fontsize=6.1, color="#555555")

    ax1.set_xticks(x)
    ax1.set_xticklabels(layers, fontsize=8.2, color=TEXT_DARK)
    ax1.set_ylabel("显式 null 拒答率 (%, ↓)", fontsize=9.0, color=TEXT_DARK, fontweight="bold")
    ax1.set_title("各层显式拒答率 (表12, 650真实录音)", fontsize=10.2, fontweight="bold", color="#111111", pad=12)
    ax1.set_ylim(0, 110)
    ax1.set_xlim(-0.55, len(layers) - 0.45)
    ax1.yaxis.grid(True, color=GRID, linewidth=0.7)
    ax1.set_axisbelow(True)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.spines["left"].set_color("#BFBFBF")
    ax1.spines["bottom"].set_color("#BFBFBF")
    ax1.tick_params(axis="y", labelsize=8.1, colors=TEXT_SUB)

    # Panel B: Table 13 Null treatment overall scores (%)
    treatments = ["Tag-Bench\n标准(null=1)", "Known-case\n(剔除null)", "Null-as-Zero\n(null计0分)"]
    sure_s = [76.28, 76.97, 74.91]
    omni_s = [62.79, 66.41, 50.08]
    cap_s = [51.23, 57.84, 12.83]

    x2 = np.arange(len(treatments))
    w2 = 0.25
    ax2.bar(x2 - w2, sure_s, width=w2, color=RED, label="SURE-Tagger")
    ax2.bar(x2, omni_s, width=w2, color=NAVY, label="Qwen3-Omni-Flash")
    ax2.bar(x2 + w2, cap_s, width=w2, color=GRAY_LIGHT, label="Qwen-Omni-Captioner")

    for i in range(len(treatments)):
        ax2.text(x2[i] - w2, sure_s[i] + 1.6, f"{sure_s[i]:.1f}", ha="center", va="bottom",
                 fontsize=7.2, color=RED, fontweight="bold")
        ax2.text(x2[i], omni_s[i] + 1.6, f"{omni_s[i]:.1f}", ha="center", va="bottom",
                 fontsize=6.9, color=NAVY)
        ax2.text(x2[i] + w2, cap_s[i] + 1.6, f"{cap_s[i]:.1f}", ha="center", va="bottom",
                 fontsize=6.9, color="#555555", fontweight="bold" if i == 2 else "normal")

    # Annotation arrow cleanly above the gray Captioner bar (no bar overlap!)
    ax2.annotate("−38.4 pt\n崩塌", xy=(2 + w2, 20.0), xytext=(2 + w2 + 0.04, 38.0),
                 ha="center", va="bottom", fontsize=7.0, color=RED, fontweight="bold",
                 bbox=dict(boxstyle="round,pad=0.18", facecolor="#FDEBEC", edgecolor=RED, lw=0.6),
                 arrowprops=dict(arrowstyle="->", color=RED, lw=1.1))

    ax2.set_xticks(x2)
    ax2.set_xticklabels(treatments, fontsize=8.3, color=TEXT_DARK)
    ax2.set_ylabel("29 轴综合得分 (%, ↑)", fontsize=9.0, color=TEXT_DARK, fontweight="bold")
    ax2.set_title("null 计分策略消融 (表13, 排除拒答套利)", fontsize=10.2, fontweight="bold", color="#111111", pad=12)
    ax2.set_ylim(0, 92)
    ax2.set_xlim(-0.55, 2.60)
    ax2.yaxis.grid(True, color=GRID, linewidth=0.7)
    ax2.set_axisbelow(True)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    ax2.spines["left"].set_color("#BFBFBF")
    ax2.spines["bottom"].set_color("#BFBFBF")
    ax2.tick_params(axis="y", labelsize=8.1, colors=TEXT_SUB)

    # Shared legend & title — well separated from subplot titles
    handles, labels = ax1.get_legend_handles_labels()
    fig.legend(handles, labels, loc="center", bbox_to_anchor=(0.5, 0.865),
               ncol=3, frameon=False, fontsize=8.8)
    fig.text(0.5, 0.945, "显式 null 拒答率与计分稳健性验证（Tag-Bench 真实语料子集）",
             ha="center", va="center", fontsize=11.4, fontweight="bold", color="#111111")
    fig.text(0.5, 0.038,
             "来源：SURE-Tagger (arXiv:2610.32198v2) Appendix D 表 12 与表 13；即便将所有 null 计为 0 分，SURE-Tagger 仍保持 74.91%。",
             ha="center", va="center", fontsize=7.6, color=TEXT_SUB)

    out = OUT_DIR / "chart_null_ablation.png"
    fig.savefig(out, dpi=300, facecolor=BG_WHITE)
    plt.close(fig)
    print(f"Saved {out.name}")


if __name__ == "__main__":
    render_finetune_1h()
    render_null_ablation()
