#!/usr/bin/env python3
"""Render high-DPI plain-Chinese Huawei-style analytical charts for SURE-Tagger PPTX."""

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
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.6, 4.65), dpi=300, facecolor=BG_WHITE)
    fig.subplots_adjust(wspace=0.28, left=0.075, right=0.98, top=0.80, bottom=0.22)

    # Panel A: Qwen3-ASR-1.7B (Table 3a)
    labels_q = ["候选池 /\nSURE-Tagger", "评测集 /\nSURE-Tagger", "随机乱挑", "候选池 /\n自由描述", "评测集 /\n自由描述"]
    means_q = [4.71, 4.96, 6.17, 6.17, 6.83]
    sds_q = [0.08, 0.27, 0.34, 1.02, 0.61]
    deltas_q = ["−14.3%", "−9.7%", "+12.3%", "+12.4%", "+24.4%"]
    colors_q = [RED, ROSE, GRAY_MID, GRAY_LIGHT, GRAY_DARK]
    base_q = 5.50

    x1 = np.arange(len(labels_q))
    ax1.bar(
        x1, means_q, yerr=sds_q, capsize=4, width=0.58,
        color=colors_q, edgecolor="none", error_kw={"ecolor": "#333333", "lw": 1.1}
    )
    ax1.axhline(base_q, color=NAVY, linestyle="--", linewidth=1.4, zorder=4)
    ax1.annotate(f"未微调基础分 {base_q:.2f}%", xy=(0.0, base_q), xytext=(0.42, 7.65),
                 color=NAVY, fontsize=7.6, fontweight="bold", ha="center", va="bottom",
                 bbox=dict(boxstyle="round,pad=0.20", facecolor="#F0F4F8", edgecolor="#C5D1DE", lw=0.7),
                 arrowprops=dict(arrowstyle="->", color=NAVY, lw=0.9, connectionstyle="arc3,rad=0.12"),
                 zorder=6)

    for i, (m, sd, d) in enumerate(zip(means_q, sds_q, deltas_q)):
        is_sure = i < 2
        txt_color = RED if is_sure else "#404040"
        ax1.text(i, m + sd + 0.18, f"{m:.2f}%\n({d})", ha="center", va="bottom",
                 fontsize=7.5, fontweight="bold" if is_sure else "normal", color=txt_color, linespacing=1.18,
                 bbox=dict(boxstyle="round,pad=0.12", facecolor="#FFFFFF", edgecolor="none", alpha=0.88),
                 zorder=5)

    ax1.set_xticks(x1)
    ax1.set_xticklabels(labels_q, fontsize=7.6, color=TEXT_DARK)
    ax1.set_ylabel("综合词/字错误率（%，越低越准）", fontsize=8.8, color=TEXT_DARK, fontweight="bold")
    ax1.set_title("Qwen3-ASR-1.7B（强底座）", fontsize=10.3, fontweight="bold", color="#111111", pad=12)
    ax1.set_ylim(0, 9.15)
    ax1.yaxis.grid(True, color=GRID, linewidth=0.7, linestyle="-")
    ax1.set_axisbelow(True)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.spines["left"].set_color("#BFBFBF")
    ax1.spines["bottom"].set_color("#BFBFBF")
    ax1.tick_params(axis="y", labelsize=8.1, colors=TEXT_SUB)

    # Panel B: Whisper-small (Table 27)
    labels_w = ["评测集 /\nSURE-Tagger", "候选池 /\nSURE-Tagger", "随机乱挑", "候选池 /\n自由描述", "评测集 /\n自由描述"]
    means_w = [31.65, 35.90, 33.94, 37.59, 37.63]
    sds_w = [1.58, 1.25, 4.18, 1.10, 3.12]
    deltas_w = ["−14.1%", "−2.6%", "−7.9%", "+2.0%", "+2.2%"]
    colors_w = [RED, ROSE, GRAY_MID, GRAY_LIGHT, GRAY_DARK]
    base_w = 36.84

    x2 = np.arange(len(labels_w))
    ax2.bar(
        x2, means_w, yerr=sds_w, capsize=4, width=0.58,
        color=colors_w, edgecolor="none", error_kw={"ecolor": "#333333", "lw": 1.1}
    )
    ax2.axhline(base_w, color=NAVY, linestyle="--", linewidth=1.4, zorder=4)
    ax2.annotate(f"未微调基础分 {base_w:.2f}%", xy=(0.0, base_w), xytext=(0.50, 42.6),
                 color=NAVY, fontsize=7.6, fontweight="bold", ha="center", va="bottom",
                 bbox=dict(boxstyle="round,pad=0.20", facecolor="#F0F4F8", edgecolor="#C5D1DE", lw=0.7),
                 arrowprops=dict(arrowstyle="->", color=NAVY, lw=0.9, connectionstyle="arc3,rad=0.12"),
                 zorder=6)

    for i, (m, sd, d) in enumerate(zip(means_w, sds_w, deltas_w)):
        is_sure = i < 2
        txt_color = RED if i == 0 else ("#9E1F24" if i == 1 else "#404040")
        ax2.text(i, m + sd + 0.72, f"{m:.2f}%\n({d})", ha="center", va="bottom",
                 fontsize=7.5, fontweight="bold" if is_sure else "normal", color=txt_color, linespacing=1.18,
                 bbox=dict(boxstyle="round,pad=0.12", facecolor="#FFFFFF", edgecolor="none", alpha=0.88),
                 zorder=5)

    ax2.set_xticks(x2)
    ax2.set_xticklabels(labels_w, fontsize=7.6, color=TEXT_DARK)
    ax2.set_ylabel("综合词/字错误率（%，越低越准）", fontsize=8.8, color=TEXT_DARK, fontweight="bold")
    ax2.set_title("Whisper-small（跨模型复核）", fontsize=10.3, fontweight="bold", color="#111111", pad=12)
    ax2.set_ylim(24, 46.2)
    ax2.yaxis.grid(True, color=GRID, linewidth=0.7, linestyle="-")
    ax2.set_axisbelow(True)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    ax2.spines["left"].set_color("#BFBFBF")
    ax2.spines["bottom"].set_color("#BFBFBF")
    ax2.tick_params(axis="y", labelsize=8.1, colors=TEXT_SUB)

    fig.text(0.5, 0.945, "只花 1 小时预算全参微调效果对比（3 次重复均值与波动）",
             ha="center", va="center", fontsize=11.6, fontweight="bold", color="#111111")
    fig.text(0.5, 0.04,
             "注：汇总英文词错率与中文、泰文字错率；括号为相对未微调基础分的变化；只有 SURE-Tagger 在 Qwen3-ASR 全部 3 次实验都稳稳降错。",
             ha="center", va="center", fontsize=7.5, color=TEXT_SUB)

    out = OUT_DIR / "chart_finetune_1h.png"
    fig.savefig(out, dpi=300, facecolor=BG_WHITE)
    plt.close(fig)
    print(f"Saved {out.name}")


def render_null_ablation() -> None:
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.0, 4.6), dpi=300, facecolor=BG_WHITE)
    fig.subplots_adjust(wspace=0.25, left=0.075, right=0.98, top=0.72, bottom=0.20)

    # Panel A: Explicit uncertainty rates (%) on 650 real clips
    layers = ["词汇内容", "说话人", "停顿节奏", "背景声音", "开放描述", "全部\n29 项"]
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
                 fontsize=6.1, color=RED, fontweight="bold")
        ax1.text(x[i] + w, cap_null[i] + 2.0, f"{cap_null[i]:.1f}", ha="center", va="bottom",
                 fontsize=6.1, color="#555555")

    ax1.set_xticks(x)
    ax1.set_xticklabels(layers, fontsize=7.6, color=TEXT_DARK)
    ax1.set_ylabel("填写“不确定”比例（%，越低越好）", fontsize=8.6, color=TEXT_DARK, fontweight="bold")
    ax1.set_title("各维度填“不确定”的比例（650 条真实录音）", fontsize=9.8, fontweight="bold", color="#111111", pad=12)
    ax1.set_ylim(0, 112)
    ax1.set_xlim(-0.55, len(layers) - 0.45)
    ax1.yaxis.grid(True, color=GRID, linewidth=0.7)
    ax1.set_axisbelow(True)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.spines["left"].set_color("#BFBFBF")
    ax1.spines["bottom"].set_color("#BFBFBF")
    ax1.tick_params(axis="y", labelsize=8.0, colors=TEXT_SUB)

    # Panel B: Scoring rule check
    treatments = ["Tag-Bench 标准\n(不确定得半分)", "只看确定项\n(剔除不确定)", "最严格计分\n(不确定计 0 分)"]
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

    ax2.annotate("−38.4 分\n大幅崩塌", xy=(2 + w2, 20.0), xytext=(2 + w2 + 0.04, 38.0),
                 ha="center", va="bottom", fontsize=7.0, color=RED, fontweight="bold",
                 bbox=dict(boxstyle="round,pad=0.18", facecolor="#FDEBEC", edgecolor=RED, lw=0.6),
                 arrowprops=dict(arrowstyle="->", color=RED, lw=1.1))

    ax2.set_xticks(x2)
    ax2.set_xticklabels(treatments, fontsize=7.6, color=TEXT_DARK)
    ax2.set_ylabel("29 项综合得分（%，越高越好）", fontsize=8.6, color=TEXT_DARK, fontweight="bold")
    ax2.set_title("换三种计分法检验：绝非靠“交白卷”刷分", fontsize=9.8, fontweight="bold", color="#111111", pad=12)
    ax2.set_ylim(0, 93)
    ax2.set_xlim(-0.55, 2.60)
    ax2.yaxis.grid(True, color=GRID, linewidth=0.7)
    ax2.set_axisbelow(True)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    ax2.spines["left"].set_color("#BFBFBF")
    ax2.spines["bottom"].set_color("#BFBFBF")
    ax2.tick_params(axis="y", labelsize=8.0, colors=TEXT_SUB)

    handles, labels = ax1.get_legend_handles_labels()
    fig.legend(handles, labels, loc="center", bbox_to_anchor=(0.5, 0.865),
               ncol=3, frameon=False, fontsize=8.8)
    fig.text(0.5, 0.945, "填“不确定”比例与防蒙猜稳健性检验（Tag-Bench 真实录音）",
             ha="center", va="center", fontsize=11.3, fontweight="bold", color="#111111")
    fig.text(0.5, 0.038,
             "数据来源：SURE-Tagger 论文真实录音实验；即使把所有“不确定”强行扣成 0 分，SURE-Tagger 仍稳居 74.91%。",
             ha="center", va="center", fontsize=7.5, color=TEXT_SUB)

    out = OUT_DIR / "chart_null_ablation.png"
    fig.savefig(out, dpi=300, facecolor=BG_WHITE)
    plt.close(fig)
    print(f"Saved {out.name}")


if __name__ == "__main__":
    render_finetune_1h()
    render_null_ablation()
