# huawei-ppt-paper

参考 [`jackylk/huawei-ppt-skills`](https://github.com/jackylk/huawei-ppt-skills)（华为汇报版视觉与论证规范）制作的论文与前沿技术系统深度洞察 PPT 合集。  
**每个子文件夹对应一份完整 PPT 及其全部过程件**（研究底稿、来源台账、页稿规划、原始论文图/自绘图表、构建脚本、渲染预览 PDF/PNG 与总览图）。

## 目录索引

| 目录 | 主题与核心内容 | 页数 / 规范 | 核心交付物 | 预览总览 |
| --- | --- | --- | --- | --- |
| [`01-sure-tagger-insight/`](01-sure-tagger-insight/) | **SURE-Tagger 论文深度洞察**（`arXiv:2610.32198v2`，ICLR 2027）：半结构化 5 层语音表征、Tag-Bench、跨 10 库组合式诊断与 1h 定向选数 | 12 页 · 16:9 原生可编辑（含演讲备注） | [`SURE-Tagger_论文深度洞察.pptx`](01-sure-tagger-insight/SURE-Tagger_论文深度洞察.pptx) | [`contact-sheet.png`](01-sure-tagger-insight/preview/contact-sheet.png) |
| [`02-aispeech-asr-insight/`](02-aispeech-asr-insight/) | **AISpeech 思必驰 ASR 完整洞察报告**：`1206-hf`（2.04B）与 `pro-1212-hf`（20.39B）双轨登顶 HF Open ASR Leaderboard、SURE-Tagger / READ / TIMUSE 三篇顶会协同、三级级联与三大垂域落地 | 12 页 · 16:9 原生可编辑（**无演讲稿，纯 PPT**） | [`AISpeech_思必驰ASR深度洞察报告.pptx`](02-aispeech-asr-insight/AISpeech_思必驰ASR深度洞察报告.pptx) | [`contact-sheet.png`](02-aispeech-asr-insight/preview/contact-sheet.png) |
| [`03-read-insight/`](03-read-insight/) | **READ 论文深度洞察**（`arXiv:2606.04680v2`，Interspeech 2026）：冻结 `CosyVoice2` 逆向 TTS 声学差异、同源注意力单调对齐、三粒度精炼（最高 −21.46%）与 0 dB 抗噪反超 ROVER | 12 页 · 16:9 原生可编辑（**无演讲稿，纯 PPT**） | [`READ_论文深度洞察.pptx`](03-read-insight/READ_论文深度洞察.pptx) | [`contact-sheet.png`](03-read-insight/preview/contact-sheet.png) |
| [`04-timuse-insight/`](04-timuse-insight/) | **TIMUSE 论文深度洞察**（`arXiv:2610.34814v1`，2026-10）：`Dream-7B` LoRA 掩码语义扩散、Token-Only CFG 流匹配、12/12 控变量全胜与极端退化文本先验增益 | 12 页 · 16:9 原生可编辑（**无演讲稿，纯 PPT**） | [`TIMUSE_论文深度洞察.pptx`](04-timuse-insight/TIMUSE_论文深度洞察.pptx) | [`contact-sheet.png`](04-timuse-insight/preview/contact-sheet.png) |

## 单项目文件夹结构规范

```text
<NN-topic-name>/
├── <主题名>.pptx               # 最终交付：16:9 原生可编辑 PowerPoint
├── slide-plan.md               # 逐页结构化页稿规划
├── research/                   # 一手文献缓存、来源台账与深度剖析底稿
│   ├── sources.md
│   ├── *-analysis.md
│   └── figures/                # 论文原图、300 DPI 自绘数据图与封面视觉
├── scripts/                    # 可完全复现的素材抓取、绘图、制表与质检脚本
│   ├── extract_assets.py
│   ├── render_charts.py
│   ├── build_deck.py
│   └── make_contact_sheet.py
└── preview/                    # LibreOffice 渲染 PDF、逐页 PNG 与 3×4 总览图
    ├── contact-sheet.png
    ├── slide-01.png ... slide-12.png
    └── <主题名>.pdf
```

## 复现方式

在任一项目目录下依次运行：

```bash
PYTHONDONTWRITEBYTECODE=1 python3 scripts/extract_assets.py      # 拉取原始论文/模型卡及原图
PYTHONDONTWRITEBYTECODE=1 python3 scripts/render_charts.py       # 生成 300 DPI 华为风分析图表
PYTHONDONTWRITEBYTECODE=1 python3 scripts/build_deck.py          # 构建原生可编辑 16:9 PPTX
PYTHONDONTWRITEBYTECODE=1 python3 scripts/make_contact_sheet.py  # 拼装 3×4 预览总览（需先用 soffice+pdftoppm 渲染）
```
