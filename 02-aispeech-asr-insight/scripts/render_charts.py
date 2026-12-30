#!/usr/bin/env python3
"""Render high-DPI Huawei-style matplotlib charts and clean vector cover visual for AISpeech ASR PPTX."""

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
ROSE = "#DC5259"
RED_PALE = "#FDEBEC"
NAVY = "#1F3A5F"
NAVY_MID = "#476589"
NAVY_PALE = "#EEF3F8"
GRAY_DARK = "#595959"
GRAY_MID = "#8C8C8C"
GRAY_LIGHT = "#B0B0B0"
GRID = "#E6E6E6"
BG_WHITE = "#FFFFFF"
TEXT_DARK = "#262626"
TEXT_SUB = "#595959"


def render_cover_visual() -> None:
    """Clean, strictly text-free Huawei editorial vector illustration for Slide 1."""
    fig, ax = plt.subplots(figsize=(6.4, 4.8), dpi=300, facecolor=BG_WHITE)
    ax.set_facecolor(BG_WHITE)
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 7.5)
    ax.axis("off")

    # Subtle background concentric arcs around entry wave
    for r in (0.65, 1.05, 1.45):
        arc = patches.Arc((2.85, 3.75), r * 2, r * 2.2, angle=0, theta1=115, theta2=245,
                          color="#E0E0E0", lw=1.0)
        ax.add_patch(arc)

    # Left: multi-layered acoustic waveform entering horizontally
    x_in = np.linspace(0.25, 3.05, 600)
    env = np.exp(-((x_in - 1.55) / 0.95) ** 2)
    for k, (freq, amp, col, lw, ls) in enumerate([
        (5.5, 1.25, "#595959", 1.35, "-"),
        (5.5, 0.95, "#8C8C8C", 1.0, "-"),
        (4.1, 0.72, "#B0B0B0", 0.9, "--"),
        (7.2, 0.55, "#BFBFBF", 0.85, "-"),
        (5.5, 0.42, "#D9D9D9", 0.8, "-"),
    ]):
        y_in = 3.75 + amp * env * np.sin(freq * (x_in - 0.25) + k * 0.42)
        ax.plot(x_in, y_in, color=col, lw=lw, ls=ls, zorder=2)

    # Horizontal signal connector lanes behind the 3 modules
    lanes_y = [2.45, 3.10, 3.75, 4.40, 5.05]
    for i, ly in enumerate(lanes_y):
        is_mid = (i == 2)
        ax.plot([3.05, 7.05], [ly, ly], color=RED if is_mid else "#D5DBE3",
                lw=1.35 if is_mid else 0.85, zorder=1)
        ax.plot([3.05, 3.35], [3.75, ly], color="#C8CDD4", lw=0.75, zorder=1)

    # Center: 3 interlocking sleek architectural cascade prism modules
    modules = [
        (3.45, 1.75, 1.05, 4.00, "#F5F7FA", NAVY, 1.6, 0.92),
        (4.65, 2.05, 1.05, 3.40, "#F8F8F9", GRAY_MID, 1.4, 0.90),
        (5.85, 1.75, 1.05, 4.00, "#FEF5F5", RED, 1.7, 0.92),
    ]
    for mx, my, mw, mh, fc, ec, lw, alpha in modules:
        box = FancyBboxPatch((mx, my), mw, mh,
                             boxstyle="round,pad=0.02,rounding_size=0.14",
                             facecolor=fc, edgecolor=ec, linewidth=lw, alpha=alpha, zorder=3)
        ax.add_patch(box)
        # Subtle inner horizontal geometric bars (abstract signal cells)
        for ry in np.linspace(my + 0.55, my + mh - 0.55, 5):
            bar_w = mw * (0.58 if abs(ry - 3.75) < 0.1 else 0.42)
            bar_c = ec if abs(ry - 3.75) < 0.1 else "#D4D8DD"
            ax.plot([mx + (mw - bar_w) / 2, mx + (mw + bar_w) / 2], [ry, ry],
                    color=bar_c, lw=2.2 if abs(ry - 3.75) < 0.1 else 1.4, solid_capstyle="round", zorder=4)
        # Tiny corner accent dot
        ax.scatter([mx + mw - 0.18], [my + mh - 0.22], s=18, color=ec, zorder=5)

    # Connecting directional chevrons between modules
    for cx in (4.575, 5.775):
        ax.annotate("", xy=(cx + 0.08, 3.75), xytext=(cx - 0.08, 3.75),
                    arrowprops=dict(arrowstyle="-|>", color=NAVY if cx < 5 else RED, lw=1.6, mutation_scale=11), zorder=6)

    # Right: Clean rising precision crest waveform + apex node
    x_out = np.linspace(7.05, 9.65, 300)
    t = (x_out - 7.05) / 2.60
    # Smooth rising crest + subtle harmonic ringdown
    crest = 2.65 + 2.35 * (t ** 1.18) - 0.42 * np.exp(-((t - 0.35) / 0.18) ** 2)
    ax.fill_between(x_out, 2.35, crest, color=NAVY_PALE, alpha=0.55, zorder=2)
    ax.plot(x_out, crest, color=NAVY, lw=2.0, zorder=4)

    # Secondary precision baseline & grid dots
    for gx in np.linspace(7.25, 9.45, 6):
        ax.plot([gx, gx], [2.35, 5.35], color="#ECEFF3", lw=0.65, zorder=1)
    for gy in (2.35, 3.10, 3.85, 4.60, 5.35):
        ax.plot([7.05, 9.65], [gy, gy], color="#ECEFF3", lw=0.65, zorder=1)

    # Restrained Huawei-red precision crest line & apex dot
    ax.plot([7.05, 9.48], [3.75, 5.02], color=RED, lw=1.0, ls="--", alpha=0.65, zorder=3)
    ax.scatter([9.48], [5.02], s=110, facecolor=BG_WHITE, edgecolor=RED, linewidth=2.2, zorder=6)
    ax.scatter([9.48], [5.02], s=26, color=RED, zorder=7)
    ax.scatter([7.05], [3.75], s=32, color=RED, zorder=6)

    # Faint precision framing dots on left waveform origin
    ax.scatter([3.05], [3.75], s=28, color=NAVY, zorder=6)

    fig.tight_layout(pad=0.1)
    out = OUT_DIR / "gen_cover_aispeech.png"
    fig.savefig(out, dpi=300, facecolor=BG_WHITE)
    plt.close(fig)
    print(f"Saved {out.name}")


def render_leaderboard_overview() -> None:
    """Two-panel chart: (A) Public-7 / Private-2 / Full-9 reconciliation, (B) 7 public splits comparison."""
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11.2, 4.55), dpi=300, facecolor=BG_WHITE,
                                   gridspec_kw={"width_ratios": [1.0, 1.48]})
    fig.subplots_adjust(wspace=0.23, left=0.06, right=0.985, top=0.75, bottom=0.20)

    # Panel A: Public-7 vs Private-2 vs Full-9
    cats = ["Public-7\n(7 公开默认集)", "Private-2*\n(2 未公开盲测集)", "Full-9 榜单总分\n(2026-12-18)"]
    w1206 = [4.74, 7.26, 5.30]   # 7.26 = back-calc (9*5.30 - 7*4.74)/2
    w1212 = [4.07, 6.89, 4.70]   # Official model card 4.066, news 6.89, news 4.70

    x = np.arange(len(cats))
    bw = 0.32
    ax1.bar(x - bw / 2, w1206, width=bw, color=NAVY, label="aispeech-ASR-1206-hf (2.04B 单模型)")
    ax1.bar(x + bw / 2, w1212, width=bw, color=RED, label="aispeech-ASR-pro-1212-hf (20.39B 集成)")

    for i, (a, b) in enumerate(zip(w1206, w1212)):
        tag_a = f"{a:.2f}%" + ("*" if i == 1 else "")
        ax1.text(x[i] - bw / 2, a + 0.16, tag_a, ha="center", va="bottom",
                 fontsize=7.3, fontweight="bold", color=NAVY)
        ax1.text(x[i] + bw / 2, b + 0.16, f"{b:.2f}%", ha="center", va="bottom",
                 fontsize=7.3, fontweight="bold", color=RED)

    # Rank badges inside Panel A
    ax1.text(1 + bw / 2, 3.45, "全榜\n#1", ha="center", va="center", fontsize=6.6, color=BG_WHITE, fontweight="bold")
    ax1.text(2 + bw / 2, 2.35, "开放权重\n#1", ha="center", va="center", fontsize=6.2, color=BG_WHITE, fontweight="bold")
    ax1.text(2 - bw / 2, 2.65, "单模型\n#2", ha="center", va="center", fontsize=6.2, color=BG_WHITE, fontweight="bold")

    ax1.set_xticks(x)
    ax1.set_xticklabels(cats, fontsize=8.0, color=TEXT_DARK)
    ax1.set_ylabel("平均词错误率 WER (%, ↓)", fontsize=8.9, fontweight="bold", color=TEXT_DARK)
    ax1.set_title("(a) 榜单口径对齐：公开 7 集 + 盲测 2 集", fontsize=10.0, fontweight="bold", color="#111111", pad=10)
    ax1.set_ylim(0, 8.85)
    ax1.yaxis.grid(True, color=GRID, lw=0.7)
    ax1.set_axisbelow(True)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.spines["left"].set_color("#BFBFBF")
    ax1.spines["bottom"].set_color("#BFBFBF")
    ax1.tick_params(axis="y", labelsize=8.0, colors=TEXT_SUB)

    # Small reconciliation formula callout
    ax1.text(0.02, 0.94, "核验：(7×4.066 + 2×6.89)/9 = 4.694% ≈ 4.70%",
             transform=ax1.transAxes, fontsize=6.5, color=TEXT_SUB,
             va="top", bbox=dict(boxstyle="round,pad=0.22", facecolor="#F5F6F8", edgecolor="#D9D9D9", lw=0.6))

    # Panel B: 7 public splits comparison
    sets = ["AMI\nCleaned", "Earnings22\nchunked", "GigaSpeech\nCleaned", "SPGI\nSpeech",
            "URGENT\n2024 强噪", "Monsoon\nen-IN", "VoxPopuli\nCleaned"]
    s1206 = [6.43, 5.16, 6.65, 1.67, 8.34, 3.16, 1.76]
    s1212 = [6.03, 3.96, 6.65, 1.52, 6.24, 2.72, 1.34]
    x2 = np.arange(len(sets))
    bw2 = 0.35

    ax2.bar(x2 - bw2 / 2, s1206, width=bw2, color=NAVY)
    ax2.bar(x2 + bw2 / 2, s1212, width=bw2, color=RED)

    for i, (a, b) in enumerate(zip(s1206, s1212)):
        ax2.text(x2[i] - bw2 / 2, a + 0.14, f"{a:.2f}", ha="center", va="bottom",
                 fontsize=6.5, color=NAVY)
        ax2.text(x2[i] + bw2 / 2, b + 0.14, f"{b:.2f}", ha="center", va="bottom",
                 fontsize=6.5, color=RED, fontweight="bold")

    # Highlight URGENT2024 drop (-25.2% relative)
    ax2.annotate("−2.10 pt\n(−25.2% rel.)", xy=(4 + bw2 / 2, 6.95), xytext=(4 + 0.25, 9.05),
                 ha="center", fontsize=6.8, fontweight="bold", color=RED,
                 bbox=dict(boxstyle="round,pad=0.18", facecolor=RED_PALE, edgecolor=RED, lw=0.65),
                 arrowprops=dict(arrowstyle="->", color=RED, lw=1.0))

    ax2.set_xticks(x2)
    ax2.set_xticklabels(sets, fontsize=7.6, color=TEXT_DARK)
    ax2.set_title("(b) 公开 7 集逐集 WER 对比（1206-hf H200 vs 1212-hf A800）", fontsize=10.0, fontweight="bold", color="#111111", pad=10)
    ax2.set_ylim(0, 10.65)
    ax2.yaxis.grid(True, color=GRID, lw=0.7)
    ax2.set_axisbelow(True)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    ax2.spines["left"].set_color("#BFBFBF")
    ax2.spines["bottom"].set_color("#BFBFBF")
    ax2.tick_params(axis="y", labelsize=8.0, colors=TEXT_SUB)

    handles, labels = ax1.get_legend_handles_labels()
    fig.legend(handles, labels, loc="center", bbox_to_anchor=(0.5, 0.875),
               ncol=2, frameon=False, fontsize=8.8)
    fig.text(0.5, 0.945, "AISpeech 双轨系统在 Open ASR Leaderboard 的公开与盲测表现（越低越优）",
             ha="center", va="center", fontsize=11.4, fontweight="bold", color="#111111")
    fig.text(0.5, 0.038,
             "注：1212-hf 官方报告 7 公开集均值 4.066%（4.07%），新浪/极客公园报道 2026-12-18 榜单 9 集均值 4.70% 与盲测 6.89%；*1206-hf 盲测均值 7.26% 为按 9 集 5.30% 与公开 7 集 4.74% 数学反推值。",
             ha="center", va="center", fontsize=7.2, color=TEXT_SUB)

    out = OUT_DIR / "chart_leaderboard_overview.png"
    fig.savefig(out, dpi=300, facecolor=BG_WHITE)
    plt.close(fig)
    print(f"Saved {out.name}")


def render_ablation_progression() -> None:
    """Two-panel chart: (A) 5-stage ablation on URGENT2024 & Public-7, (B) adaptive cascade RTFx across 11 splits."""
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11.2, 4.5), dpi=300, facecolor=BG_WHITE,
                                   gridspec_kw={"width_ratios": [1.08, 1.15]})
    fig.subplots_adjust(wspace=0.33, left=0.065, right=0.975, top=0.80, bottom=0.22)

    # Panel A: 5-stage progression (Table 2 of docs/TECHNICAL_REPORT.md)
    stages = ["Base\nCascade", "+RE-USE\n& READ", "+Bidir\nBayes-READ", "+Audio-GER\nLoRA", "+Dream-GSR\nTri-Token"]
    urgent = [7.19, 6.46, 6.35, 6.26, 6.24]
    pub7 = [4.21, 4.09, 4.08, 4.07, 4.066]

    x = np.arange(len(stages))
    ax1.plot(x, urgent, marker="o", markersize=7.5, lw=2.4, color=RED, label="URGENT2024 强噪 WER (%)")
    ax1.fill_between(x, urgent, 5.7, color=RED_PALE, alpha=0.55)
    for i, v in enumerate(urgent):
        dy = 0.14 if i != 2 else 0.16
        ax1.text(i, v + dy, f"{v:.2f}%", ha="center", va="bottom",
                 fontsize=7.6, fontweight="bold", color=RED)

    ax1.set_ylim(5.05, 7.72)
    ax1.set_ylabel("URGENT2024 强噪 WER (%, ↓)", fontsize=8.6, fontweight="bold", color=RED)
    ax1.tick_params(axis="y", labelsize=7.9, colors=RED)
    ax1.set_xticks(x)
    ax1.set_xticklabels(stages, fontsize=7.6, color=TEXT_DARK)
    ax1.yaxis.grid(True, color=GRID, lw=0.7)
    ax1.set_axisbelow(True)
    ax1.spines["top"].set_visible(False)
    ax1.spines["left"].set_color(RED)
    ax1.spines["bottom"].set_color("#BFBFBF")

    ax1r = ax1.twinx()
    ax1r.plot(x, pub7, marker="s", markersize=6.2, lw=2.1, ls="--", color=NAVY, label="Public-7 官方均值 (%)")
    for i, v in enumerate(pub7):
        ax1r.text(i, v - 0.032, f"{v:.2f}%" if i < 4 else "4.066%",
                  ha="center", va="top", fontsize=7.1, fontweight="bold", color=NAVY,
                  bbox=dict(boxstyle="round,pad=0.08", facecolor=BG_WHITE, edgecolor="none", alpha=0.85))
    ax1r.set_ylim(3.96, 4.78)
    ax1r.set_ylabel("Public-7 均值 WER (%, ↓)", fontsize=8.6, fontweight="bold", color=NAVY)
    ax1r.tick_params(axis="y", labelsize=7.9, colors=NAVY)
    ax1r.spines["top"].set_visible(False)
    ax1r.spines["right"].set_color(NAVY)
    ax1r.spines["left"].set_visible(False)

    # Combined legend inside top right of Panel A
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax1r.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True,
               facecolor=BG_WHITE, edgecolor="#E0E0E0", fontsize=7.2)
    ax1.set_title("(a) 五阶段架构消融：强噪相对降错 13.2%", fontsize=10.0, fontweight="bold", color="#111111", pad=12)

    # Annotation badge for total drop (clean open space between curves)
    ax1.annotate("累计 −0.95 pt\n(−13.2% rel.)", xy=(4, 6.24), xytext=(3.15, 6.82),
                 ha="center", fontsize=7.0, fontweight="bold", color=RED,
                 bbox=dict(boxstyle="round,pad=0.18", facecolor=BG_WHITE, edgecolor=RED, lw=0.7),
                 arrowprops=dict(arrowstyle="->", color=RED, lw=1.0))

    # Panel B: Adaptive RTFx across splits (NVIDIA A800-80GB)
    ds_names = [
        "URGENT24 (强噪)",
        "Earnings22 (财报)",
        "VoiceCodeBench",
        "GigaSpeech",
        "AMI (会议)",
        "VoxPopuli",
        "LS test.other",
        "URGENT-Clean",
        "Public-7 池化汇总",
        "Monsoon (en-IN)",
        "LS test.clean",
        "SPGISpeech",
    ]
    rtfx = [9.42, 24.98, 47.79, 50.11, 55.46, 63.83, 67.83, 72.20, 81.63, 81.66, 118.91, 149.82]
    colors_b = [RED if "强噪" in n or "池化" in n else (GRAY_MID if "VoiceCode" in n else NAVY) for n in ds_names]

    y = np.arange(len(ds_names))
    ax2.barh(y, rtfx, height=0.64, color=colors_b)
    for i, v in enumerate(rtfx):
        ax2.text(v + 2.2, i, f"{v:.1f}×", va="center", ha="left",
                 fontsize=7.3, fontweight="bold" if colors_b[i] == RED else "normal",
                 color=RED if colors_b[i] == RED else "#333333")

    ax2.set_yticks(y)
    ax2.set_yticklabels(ds_names, fontsize=7.6, color=TEXT_DARK)
    ax2.set_xlabel("推理吞吐 RTFx（音频时长 / 解码时间，↑，A800-80GB）", fontsize=8.4, fontweight="bold", color=TEXT_DARK)
    ax2.set_title("(b) 动态级联算力分配：干净集早退 150×，强噪深修 9.4×", fontsize=10.0, fontweight="bold", color="#111111", pad=12)
    ax2.set_xlim(0, 174)
    ax2.xaxis.grid(True, color=GRID, lw=0.7)
    ax2.set_axisbelow(True)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    ax2.spines["left"].set_color("#BFBFBF")
    ax2.spines["bottom"].set_color("#BFBFBF")
    ax2.tick_params(axis="x", labelsize=7.9, colors=TEXT_SUB)

    fig.text(0.5, 0.945, "aispeech-ASR-pro-1212-hf 官方消融递进与自适应吞吐画像（NVIDIA A800-SXM4-80GB）",
             ha="center", va="center", fontsize=11.3, fontweight="bold", color="#111111")
    fig.text(0.5, 0.038,
             "数据来源：AISpeech/aispeech-ASR-pro-1212-hf docs/TECHNICAL_REPORT.md 与 system.json；Public-7 池化 154.57 小时音频共耗时 113.62 分钟（81.63× RTFx）。",
             ha="center", va="center", fontsize=7.3, color=TEXT_SUB)

    out = OUT_DIR / "chart_ablation_progression.png"
    fig.savefig(out, dpi=300, facecolor=BG_WHITE)
    plt.close(fig)
    print(f"Saved {out.name}")


def render_self_asr_roi() -> None:
    """Slide 12: ROI quadrant matrix for self-developed ASR adoption of AISpeech's 3-paper playbook."""
    fig, ax = plt.subplots(figsize=(6.3, 4.35), dpi=300, facecolor=BG_WHITE)
    ax.set_facecolor(BG_WHITE)

    # Quadrant background tint
    ax.axvspan(0.5, 5.0, ymin=0.5, ymax=1.0, color="#FDEBEC", alpha=0.55, zorder=0)  # High ROI
    ax.axvspan(5.0, 9.6, ymin=0.5, ymax=1.0, color="#EEF3F8", alpha=0.55, zorder=0)  # Core Strategic
    ax.axvspan(0.5, 5.0, ymin=0.0, ymax=0.5, color="#F5F6F8", alpha=0.60, zorder=0)  # Quick Enable
    ax.axvspan(5.0, 9.6, ymin=0.0, ymax=0.5, color="#FAFAFB", alpha=0.60, zorder=0)  # Low Priority

    # Quadrant dividers
    ax.axvline(5.0, color="#BFBFBF", lw=1.0, ls="--", zorder=1)
    ax.axhline(5.0, color="#BFBFBF", lw=1.0, ls="--", zorder=1)

    # Quadrant labels
    ax.text(0.8, 9.95, "★ 优先落地（高 ROI · 快见效）", fontsize=7.6, fontweight="bold", color=RED, va="top")
    ax.text(9.3, 9.95, "◆ 中期核心攻坚", fontsize=7.6, fontweight="bold", color=NAVY, ha="right", va="top")
    ax.text(0.8, 0.55, "轻量辅助工具", fontsize=7.1, color=GRAY_DARK, va="bottom")
    ax.text(9.3, 0.55, "慎投 / 延后评估", fontsize=7.1, color=GRAY_MID, ha="right", va="bottom")

    # (name, complexity_x, benefit_y, size, color, offset_xy, ha)
    items = [
        ("① SURE 多维诊断\n& 1% 定向选数", 2.35, 8.20, 420, RED, (0, -27), "center"),
        ("② READ 离线质检\n& 伪标签清洗", 1.85, 6.20, 320, RED, (15, -3), "left"),
        ("③ 2B 单模型\nREAD-RL (GSPO)", 4.15, 8.55, 460, RED, (0, -28), "center"),
        ("④ 快一致早退\n& SNR 门控级联", 5.95, 7.65, 360, NAVY, (0, -27), "center"),
        ("⑤ 合规判别解码 +\n生成验音解耦", 7.80, 6.45, 340, NAVY, (0, -25), "center"),
        ("⑥ 离线 20B 教师\n蒸馏反哺流式小模型", 8.20, 8.55, 480, NAVY, (0, -28), "center"),
        ("直接上线 59 GiB\n全量重集成", 8.50, 2.70, 230, GRAY_MID, (-6, 22), "center"),
    ]

    for label, cx, cy, sz, col, (ox, oy), ha in items:
        ax.scatter(cx, cy, s=sz, facecolor=col, edgecolor=BG_WHITE, linewidth=1.8, alpha=0.92, zorder=4)
        ax.annotate(label, (cx, cy), xytext=(ox, oy), textcoords="offset points",
                    ha=ha, va="center", fontsize=6.9, fontweight="bold" if col != GRAY_MID else "normal",
                    color="#111111" if col != GRAY_MID else GRAY_DARK,
                    bbox=dict(boxstyle="round,pad=0.14", facecolor=BG_WHITE, edgecolor="none", alpha=0.78),
                    zorder=5)

    # Numbered markers inside bubbles
    nums = ["1", "2", "3", "4", "5", "6", "×"]
    for (_, cx, cy, _, _, _, _), n in zip(items, nums):
        ax.text(cx, cy, n, ha="center", va="center", fontsize=8.0, fontweight="bold", color=BG_WHITE, zorder=6)

    ax.set_xlim(0.5, 9.6)
    ax.set_ylim(0.3, 10.2)
    ax.set_xlabel("工程实施复杂度 / 算力投入（→ 越高）", fontsize=8.5, fontweight="bold", color=TEXT_DARK, labelpad=6)
    ax.set_ylabel("业务 WER 改善与抗噪收益（→ 越高）", fontsize=8.5, fontweight="bold", color=TEXT_DARK, labelpad=6)
    ax.set_xticks([2, 5, 8])
    ax.set_xticklabels(["低（周级/现成）", "中（月级/训练）", "高（多卡/重构）"], fontsize=7.6, color=TEXT_SUB)
    ax.set_yticks([2, 5, 8])
    ax.set_yticklabels(["低", "中", "高"], fontsize=7.8, color=TEXT_SUB)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#BFBFBF")
    ax.spines["bottom"].set_color("#BFBFBF")
    ax.set_title("自研 ASR 升级举措 ROI 四象限矩阵（按优先级推进）",
                 fontsize=9.8, fontweight="bold", color="#111111", pad=10, loc="left")

    fig.subplots_adjust(left=0.11, right=0.97, top=0.90, bottom=0.14)
    out = OUT_DIR / "chart_self_asr_roi.png"
    fig.savefig(out, dpi=300, facecolor=BG_WHITE)
    plt.close(fig)
    print(f"Saved {out.name}")


if __name__ == "__main__":
    render_cover_visual()
    render_leaderboard_overview()
    render_ablation_progression()
    render_self_asr_roi()

