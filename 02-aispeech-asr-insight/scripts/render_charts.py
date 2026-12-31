#!/usr/bin/env python3
"""Render high-DPI Huawei-style matplotlib charts in 100% plain Chinese with ZERO abbreviations."""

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
NAVY = "#1F3A5F"
GRAY_DARK = "#595959"
GRAY_MID = "#8C8C8C"
GRID = "#E6E6E6"
BG_WHITE = "#FFFFFF"
TEXT_DARK = "#262626"
TEXT_SUB = "#595959"
NAVY_PALE = "#EEF3F8"


def render_cover_visual() -> None:
    """Clean, strictly text-free Huawei editorial vector illustration for Slide 1."""
    fig, ax = plt.subplots(figsize=(6.4, 4.8), dpi=300, facecolor=BG_WHITE)
    ax.set_facecolor(BG_WHITE)
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 7.5)
    ax.axis("off")

    for r in (0.65, 1.05, 1.45):
        arc = patches.Arc((2.85, 3.75), r * 2, r * 2.2, angle=0, theta1=115, theta2=245,
                          color="#E0E0E0", lw=1.0)
        ax.add_patch(arc)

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

    lanes_y = [2.45, 3.10, 3.75, 4.40, 5.05]
    for i, ly in enumerate(lanes_y):
        is_mid = (i == 2)
        ax.plot([3.05, 7.05], [ly, ly], color=RED if is_mid else "#D5DBE3",
                lw=1.35 if is_mid else 0.85, zorder=1)
        ax.plot([3.05, 3.35], [3.75, ly], color="#C8CDD4", lw=0.75, zorder=1)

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
        for ry in np.linspace(my + 0.55, my + mh - 0.55, 5):
            bar_w = mw * (0.58 if abs(ry - 3.75) < 0.1 else 0.42)
            bar_c = ec if abs(ry - 3.75) < 0.1 else "#D4D8DD"
            ax.plot([mx + (mw - bar_w) / 2, mx + (mw + bar_w) / 2], [ry, ry],
                    color=bar_c, lw=2.2 if abs(ry - 3.75) < 0.1 else 1.4, solid_capstyle="round", zorder=4)
        ax.scatter([mx + mw - 0.18], [my + mh - 0.22], s=18, color=ec, zorder=5)

    for cx in (4.575, 5.775):
        ax.annotate("", xy=(cx + 0.08, 3.75), xytext=(cx - 0.08, 3.75),
                    arrowprops=dict(arrowstyle="-|>", color=NAVY if cx < 5 else RED, lw=1.6, mutation_scale=11), zorder=6)

    x_out = np.linspace(7.05, 9.65, 300)
    t = (x_out - 7.05) / 2.60
    crest = 2.65 + 2.35 * (t ** 1.18) - 0.42 * np.exp(-((t - 0.35) / 0.18) ** 2)
    ax.fill_between(x_out, 2.35, crest, color=NAVY_PALE, alpha=0.55, zorder=2)
    ax.plot(x_out, crest, color=NAVY, lw=2.0, zorder=4)

    for gx in np.linspace(7.25, 9.45, 6):
        ax.plot([gx, gx], [2.35, 5.35], color="#ECEFF3", lw=0.65, zorder=1)
    for gy in (2.35, 3.10, 3.85, 4.60, 5.35):
        ax.plot([7.05, 9.65], [gy, gy], color="#ECEFF3", lw=0.65, zorder=1)

    ax.plot([7.05, 9.48], [3.75, 5.02], color=RED, lw=1.0, ls="--", alpha=0.65, zorder=3)
    ax.scatter([9.48], [5.02], s=110, facecolor=BG_WHITE, edgecolor=RED, linewidth=2.2, zorder=6)
    ax.scatter([9.48], [5.02], s=26, color=RED, zorder=7)
    ax.scatter([7.05], [3.75], s=32, color=RED, zorder=6)
    ax.scatter([3.05], [3.75], s=28, color=NAVY, zorder=6)

    fig.tight_layout(pad=0.1)
    out = OUT_DIR / "gen_cover_aispeech.png"
    fig.savefig(out, dpi=300, facecolor=BG_WHITE, bbox_inches="tight", pad_inches=0.05)
    plt.close(fig)
    print(f"Saved {out.name}")


def render_leaderboard_overview() -> None:
    """Slide 5: Plain-Chinese leaderboard comparison (zero abbreviations)."""
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11.8, 4.75), dpi=300,
                                   gridspec_kw={"width_ratios": [1.0, 1.32], "wspace": 0.24})
    fig.patch.set_facecolor(BG_WHITE)

    groups = ["公开 7 个\n测试集平均", "未公开 2 个\n盲测集平均*", "全部 9 个\n测试集总平均"]
    v1206 = [4.74, 7.26, 5.30]
    v1212 = [4.07, 6.89, 4.70]
    x = np.arange(len(groups))
    w = 0.34

    b1 = ax1.bar(x - w / 2, v1206, w, color=NAVY, label="单模型轻量版（基于 Qwen3-ASR，20.4 亿）")
    b2 = ax1.bar(x + w / 2, v1212, w, color=RED, label="旗舰集成版（203.9 亿参数）")

    for rect, val in zip(b1, v1206):
        lbl = f"{val:.2f}%*" if abs(val - 7.26) < 0.01 else f"{val:.2f}%"
        ax1.text(rect.get_x() + rect.get_width() / 2, val + 0.14, lbl,
                 ha="center", va="bottom", fontsize=7.9, fontweight="bold", color=NAVY)
    for rect, val in zip(b2, v1212):
        ax1.text(rect.get_x() + rect.get_width() / 2, val + 0.14, f"{val:.2f}%",
                 ha="center", va="bottom", fontsize=8.1, fontweight="bold", color=RED)

    ax1.text(1 + w / 2, 3.6, "全榜\n总第 1", ha="center", va="center",
             fontsize=6.9, fontweight="bold", color=BG_WHITE)
    ax1.text(2 + w / 2, 2.35, "开放权重\n第 1", ha="center", va="center",
             fontsize=6.9, fontweight="bold", color=BG_WHITE)
    ax1.text(2 - w / 2, 2.65, "单模型\n第 2", ha="center", va="center",
             fontsize=6.9, fontweight="bold", color=BG_WHITE)

    ax1.text(0.02, 0.94, "口径核验：(7×4.066 + 2×6.89) ÷ 9 = 4.694% ≈ 4.70%",
             transform=ax1.transAxes, fontsize=7.0, color=TEXT_SUB,
             bbox=dict(boxstyle="round,pad=0.22", facecolor="#F5F6F8", edgecolor="#D9D9D9", lw=0.7))

    ax1.set_xticks(x)
    ax1.set_xticklabels(groups, fontsize=8.4, color=TEXT_DARK, fontweight="bold")
    ax1.set_ylabel("平均词错误率（越低越准）", fontsize=8.8, fontweight="bold", color=TEXT_DARK)
    ax1.set_ylim(0, 8.95)
    ax1.set_title("（一）总榜口径对比：公开测试集 + 盲测集", fontsize=10.0, fontweight="bold", color="#111111", pad=12)
    ax1.yaxis.grid(True, color=GRID, lw=0.75)
    ax1.set_axisbelow(True)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.spines["left"].set_color("#BFBFBF")
    ax1.spines["bottom"].set_color("#BFBFBF")
    ax1.tick_params(axis="y", labelsize=8.0, colors=TEXT_SUB)

    # Panel B: 7 public datasets in plain Chinese
    ds_labels = ["多人会议\n录音集", "财报电话\n长录音集", "大规模综合\n语音集", "财经演讲\n语音集",
                 "强噪声\n测试集", "印度口音\n英语集", "欧洲议会\n演讲集"]
    d1206 = [6.43, 5.16, 6.65, 1.67, 8.34, 3.16, 1.76]
    d1212 = [6.03, 3.96, 6.65, 1.52, 6.24, 2.72, 1.34]
    x2 = np.arange(len(ds_labels))
    w2 = 0.35

    ax2.bar(x2 - w2 / 2, d1206, w2, color=NAVY)
    ax2.bar(x2 + w2 / 2, d1212, w2, color=RED)

    for i, (a, b) in enumerate(zip(d1206, d1212)):
        ax2.text(i - w2 / 2, a + 0.14, f"{a:.2f}", ha="center", va="bottom", fontsize=7.0, color=NAVY)
        ax2.text(i + w2 / 2, b + 0.14, f"{b:.2f}", ha="center", va="bottom", fontsize=7.0, color=RED, fontweight="bold")

    ax2.annotate("降 2.10 个百分点\n（相对少错 25.2%）", xy=(4 + w2 / 2, 6.75), xytext=(4.05, 8.65),
                 ha="center", fontsize=6.9, fontweight="bold", color=RED,
                 bbox=dict(boxstyle="round,pad=0.2", facecolor="#FDEBEC", edgecolor=RED, lw=0.7),
                 arrowprops=dict(arrowstyle="->", color=RED, lw=1.0))

    ax2.set_xticks(x2)
    ax2.set_xticklabels(ds_labels, fontsize=7.6, color=TEXT_DARK)
    ax2.set_ylim(0, 10.6)
    ax2.set_title("（二）公开 7 个测试集逐项词错误率对比（单位：%）", fontsize=10.0, fontweight="bold", color="#111111", pad=12)
    ax2.yaxis.grid(True, color=GRID, lw=0.75)
    ax2.set_axisbelow(True)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    ax2.spines["left"].set_color("#BFBFBF")
    ax2.spines["bottom"].set_color("#BFBFBF")
    ax2.tick_params(axis="y", labelsize=8.0, colors=TEXT_SUB)

    fig.legend([b1[0], b2[0]], ["单模型轻量版（基于 Qwen3-ASR，20.4 亿）", "旗舰集成版（203.9 亿参数）"],
               loc="upper center", bbox_to_anchor=(0.5, 0.925), ncol=2, frameon=False, fontsize=9.0)
    fig.text(0.5, 0.968, "思必驰双版本在国际公开英语语音识别排行榜的成绩对比（数字越低越准）",
             ha="center", va="center", fontsize=11.6, fontweight="bold", color="#111111")
    fig.text(0.5, 0.035,
             "注：旗舰集成版在 A800 显卡实测，单模型轻量版在 H200 显卡实测；* 单模型盲测值 7.26% 系根据总平均 5.30% 与公开 7 集 4.74% 反推得出。",
             ha="center", va="center", fontsize=7.4, color=TEXT_SUB)

    fig.subplots_adjust(left=0.068, right=0.98, top=0.81, bottom=0.145)
    out = OUT_DIR / "chart_leaderboard_overview.png"
    fig.savefig(out, dpi=300, facecolor=BG_WHITE)
    plt.close(fig)
    print(f"Saved {out.name}")


def render_ablation_progression() -> None:
    """Slide 10: Plain-Chinese 5-step ablation curve & adaptive speed bar chart (zero abbreviations)."""
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12.2, 4.75), dpi=300,
                                   gridspec_kw={"width_ratios": [1.02, 1.15], "wspace": 0.48})
    fig.patch.set_facecolor(BG_WHITE)
    fig.subplots_adjust(left=0.068, right=0.978, top=0.81, bottom=0.16)

    steps = ["第一步\n基础三级\n会诊架构", "第二步\n加判别增强\n与反向校验", "第三步\n升级双向\n四架构校验",
             "第四步\n加极吵外挂\n纠错模块", "第五步\n加修复音频\n第三路参考"]
    urgent = [7.19, 6.46, 6.35, 6.26, 6.24]
    pub7 = [4.21, 4.09, 4.08, 4.07, 4.066]
    x = np.arange(len(steps))

    ax1.plot(x, urgent, marker="o", markersize=7.0, lw=2.5, color=RED, label="强噪声测试集词错误率（左轴）")
    ax1.fill_between(x, urgent, 5.7, color=RED, alpha=0.06)
    for i, v in enumerate(urgent):
        ax1.text(i, v + 0.13, f"{v:.2f}%", ha="center", va="bottom",
                 fontsize=7.6, fontweight="bold", color=RED)

    ax1.set_xticks(x)
    ax1.set_xticklabels(steps, fontsize=7.0, color=TEXT_DARK)
    ax1.set_ylabel("强噪声测试集词错误率（越低越准）", fontsize=8.3, fontweight="bold", color=RED)
    ax1.set_ylim(5.1, 7.8)
    ax1.tick_params(axis="y", labelsize=7.8, colors=RED)
    ax1.yaxis.grid(True, color=GRID, lw=0.7)
    ax1.set_axisbelow(True)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.spines["left"].set_color(RED)
    ax1.spines["bottom"].set_color("#BFBFBF")

    ax1r = ax1.twinx()
    ax1r.plot(x, pub7, marker="s", markersize=6.0, lw=2.1, ls="--", color=NAVY, label="公开 7 集平均词错误率（右轴）")
    for i, v in enumerate(pub7):
        ax1r.text(i, v - 0.032, f"{v:.2f}%" if i < 4 else "4.066%",
                  ha="center", va="top", fontsize=7.0, fontweight="bold", color=NAVY,
                  bbox=dict(boxstyle="round,pad=0.08", facecolor=BG_WHITE, edgecolor="none", alpha=0.88))
    ax1r.set_ylim(3.95, 4.82)
    ax1r.set_ylabel("公开 7 集平均词错误率（越低越准）", fontsize=8.3, fontweight="bold", color=NAVY)
    ax1r.tick_params(axis="y", labelsize=7.8, colors=NAVY)
    ax1r.spines["top"].set_visible(False)
    ax1r.spines["right"].set_color(NAVY)
    ax1r.spines["left"].set_visible(False)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax1r.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True,
               facecolor=BG_WHITE, edgecolor="#E0E0E0", fontsize=7.1)
    ax1.set_title("（一）五步叠加验证：强噪声相对少错 13.2%", fontsize=9.8, fontweight="bold", color="#111111", pad=12)

    ax1.annotate("累计少错 0.95 个百分点\n（相对下降 13.2%）", xy=(4, 6.24), xytext=(2.85, 6.86),
                 ha="center", fontsize=6.9, fontweight="bold", color=RED,
                 bbox=dict(boxstyle="round,pad=0.18", facecolor=BG_WHITE, edgecolor=RED, lw=0.7),
                 arrowprops=dict(arrowstyle="->", color=RED, lw=1.0))

    # Panel B: Adaptive processing speed multipliers in plain Chinese
    ds_names = [
        "强噪声测试集",
        "财报电话长录音集",
        "编程语音测试集",
        "大规模综合语音集",
        "多人会议录音集",
        "欧洲议会演讲集",
        "较难朗读测试集",
        "去噪版干净测试集",
        "公开 7 集汇总速度",
        "印度口音英语集",
        "安静朗读测试集",
        "财经演讲语音集",
    ]
    speeds = [9.42, 24.98, 47.79, 50.11, 55.46, 63.83, 67.83, 72.20, 81.63, 81.66, 118.91, 149.82]
    colors_b = [RED if ("强噪声" in n or "汇总" in n) else (GRAY_MID if "编程" in n else NAVY) for n in ds_names]

    y = np.arange(len(ds_names))
    ax2.barh(y, speeds, height=0.64, color=colors_b)
    for i, v in enumerate(speeds):
        ax2.text(v + 2.2, i, f"{v:.1f} 倍", va="center", ha="left",
                 fontsize=7.2, fontweight="bold" if colors_b[i] == RED else "normal",
                 color=RED if colors_b[i] == RED else "#333333")

    ax2.set_yticks(y)
    ax2.set_yticklabels(ds_names, fontsize=7.5, color=TEXT_DARK)
    ax2.set_xlabel("实时处理速度倍率（1 秒钟能处理多少秒音频，越高越快）", fontsize=8.0, fontweight="bold", color=TEXT_DARK)
    ax2.set_title("（二）动态派单速度：干净句近 150 倍，极吵句 9.4 倍", fontsize=9.8, fontweight="bold", color="#111111", pad=12)
    ax2.set_xlim(0, 178)
    ax2.xaxis.grid(True, color=GRID, lw=0.7)
    ax2.set_axisbelow(True)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    ax2.spines["left"].set_color("#BFBFBF")
    ax2.spines["bottom"].set_color("#BFBFBF")
    ax2.tick_params(axis="x", labelsize=7.8, colors=TEXT_SUB)

    fig.text(0.5, 0.945, "旗舰集成版五步拆账验证与动态处理速度画像（A800 大显存显卡实测）",
             ha="center", va="center", fontsize=11.3, fontweight="bold", color="#111111")
    fig.text(0.5, 0.036,
             "数据来源：思必驰官方技术报告；公开 7 个测试集共 154.57 小时音频，总耗时 113.62 分钟（汇总速度 81.6 倍实时）。",
             ha="center", va="center", fontsize=7.3, color=TEXT_SUB)

    out = OUT_DIR / "chart_ablation_progression.png"
    fig.savefig(out, dpi=300, facecolor=BG_WHITE)
    plt.close(fig)
    print(f"Saved {out.name}")


def render_self_asr_roi() -> None:
    """Slide 12: Plain-Chinese investment vs benefit quadrant chart (zero abbreviations)."""
    fig, ax = plt.subplots(figsize=(6.35, 4.35), dpi=300, facecolor=BG_WHITE)
    ax.set_facecolor(BG_WHITE)

    ax.axvspan(0.5, 5.0, ymin=0.5, ymax=1.0, color="#FDEBEC", alpha=0.55, zorder=0)
    ax.axvspan(5.0, 9.6, ymin=0.5, ymax=1.0, color="#EEF3F8", alpha=0.55, zorder=0)
    ax.axvspan(0.5, 5.0, ymin=0.0, ymax=0.5, color="#F5F6F8", alpha=0.60, zorder=0)
    ax.axvspan(5.0, 9.6, ymin=0.0, ymax=0.5, color="#FAFAFB", alpha=0.60, zorder=0)

    ax.axvline(5.0, color="#BFBFBF", lw=1.0, ls="--", zorder=1)
    ax.axhline(5.2, color="#BFBFBF", lw=1.0, ls="--", zorder=1)

    ax.text(0.75, 9.85, "★ 优先做（花钱少 · 见效快）", fontsize=7.5, fontweight="bold", color=RED, va="top")
    ax.text(9.35, 9.85, "◆ 中期重点攻坚", fontsize=7.5, fontweight="bold", color=NAVY, ha="right", va="top")
    ax.text(0.75, 0.58, "辅助小工具", fontsize=7.0, color=GRAY_DARK, va="bottom")
    ax.text(9.35, 0.58, "不建议直接照搬", fontsize=7.0, color=GRAY_MID, ha="right", va="bottom")

    items = [
        ("① 给录音贴标签\n精准挑 1% 数据补短板", 2.30, 8.20, 420, RED, (0, -28), "center"),
        ("② 反向听音校验\n清洗脏伪标注", 1.75, 6.20, 320, RED, (15, -2), "left"),
        ("③ 轻量单模型做\n听音奖励强化学习", 4.15, 8.55, 450, RED, (0, -28), "center"),
        ("④ 简单句秒放行\n吵闹句分级请会诊", 5.95, 7.65, 360, NAVY, (0, -27), "center"),
        ("⑤ 判别增强转写 +\n生成修复仅验音", 7.80, 6.85, 340, NAVY, (0, -24), "center"),
        ("⑥ 离线大集成老师\n教导轻量流式小模型", 8.20, 8.55, 470, NAVY, (0, -28), "center"),
        ("直接把 59 GB 重集成\n搬上线上并发服务", 8.45, 2.70, 230, GRAY_MID, (-4, 24), "center"),
    ]

    for label, cx, cy, sz, col, (ox, oy), ha in items:
        ax.scatter(cx, cy, s=sz, facecolor=col, edgecolor=BG_WHITE, linewidth=1.8, alpha=0.92, zorder=4)
        ax.annotate(label, (cx, cy), xytext=(ox, oy), textcoords="offset points",
                    ha=ha, va="center", fontsize=6.7, fontweight="bold" if col != GRAY_MID else "normal",
                    color="#111111" if col != GRAY_MID else GRAY_DARK,
                    bbox=dict(boxstyle="round,pad=0.14", facecolor=BG_WHITE, edgecolor="none", alpha=0.80),
                    zorder=5)

    nums = ["1", "2", "3", "4", "5", "6", "×"]
    for (_, cx, cy, _, _, _, _), n in zip(items, nums):
        ax.text(cx, cy, n, ha="center", va="center", fontsize=8.0, fontweight="bold", color=BG_WHITE, zorder=6)

    ax.set_xlim(0.5, 9.6)
    ax.set_ylim(0.3, 10.2)
    ax.set_xlabel("工程开发难度与算力花销（→ 越往右越费劲）", fontsize=8.2, fontweight="bold", color=TEXT_DARK, labelpad=6)
    ax.set_ylabel("准度提升与抗噪收益（→ 越往上越划算）", fontsize=8.2, fontweight="bold", color=TEXT_DARK, labelpad=6)
    ax.set_xticks([2, 5, 8])
    ax.set_xticklabels(["低（几周搞定）", "中（需要训练）", "高（多卡重构）"], fontsize=7.5, color=TEXT_SUB)
    ax.set_yticks([2, 5.2, 8.2])
    ax.set_yticklabels(["低", "中", "高"], fontsize=7.7, color=TEXT_SUB)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#BFBFBF")
    ax.spines["bottom"].set_color("#BFBFBF")
    ax.set_title("自研语音识别六大改进动作“花销—收益”优先级图",
                 fontsize=9.6, fontweight="bold", color="#111111", pad=10, loc="left")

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
