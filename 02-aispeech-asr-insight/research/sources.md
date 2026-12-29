# AISpeech 思必驰 ASR 完整洞察报告 — 来源索引与素材台账

> 核验与访问日期：2026年12月29日

## 一、8 项核心一手文献与公开来源

1. **`AISpeech/aispeech-ASR-pro-1212-hf` Model Card / `system.json` / `docs/TECHNICAL_REPORT.md`**
   - 链接：https://huggingface.co/AISpeech/aispeech-ASR-pro-1212-hf
   - 本地缓存：`research/modelcard_1212.md`、`research/system_1212.json`、`research/technical_report_1212.md`
2. **`AISpeech/aispeech-ASR-1206-hf` Model Card**
   - 链接：https://huggingface.co/AISpeech/aispeech-ASR-1206-hf
   - 本地缓存：`research/modelcard_1206.md`
3. **AISpeech Hugging Face Organization Overview**
   - 链接：https://huggingface.co/AISpeech
   - 核心信息：Cambridge 2007 / Suzhou 2008、“模芯云用”全栈自研、AISpeech–SJTU Joint R&D Center（X-LANCE Lab）、江苏省语言计算及应用重点实验室、国家开放创新平台、中国企业主导的首个车载语音交互 ITU 国际标准。
4. **SURE-Tagger** — Peng et al. (2026), *Structured Speech Representations for Compositional Evaluation and Targeted Data Selection*, arXiv:2610.32198v2 (ICLR 2027)
   - 链接：https://arxiv.org/abs/2610.32198
5. **READ** — Li et al. (2026), *Read What You Hear: Reference-Free Hypotheses Evaluation with Acoustic Discrepancy*, Interspeech 2026, arXiv:2606.04680v2
   - 链接：https://arxiv.org/abs/2606.04680
6. **TIMUSE** — Guo et al. (2026), *TIMUSE: Text-Initialized Masked Semantic Token Modeling for Universal Speech Enhancement*, arXiv:2610.34814v1
   - 链接：https://arxiv.org/abs/2610.34814
7. **Hugging Face Open ASR Leaderboard**
   - 链接：https://huggingface.co/spaces/hf-audio/open_asr_leaderboard
   - 版本元数据：`VERSIONS["23-12-2026"]`（v1.21.0）核验 9 个默认英文评测集组成：`AMI-Cleaned`、`Earnings22-Cleaned-AA-chunked`、`Gigaspeech-Cleaned`、`SPGISpeech`、`URGENT24`、`Voice Arena Monsoon`、`Voxpopuli-AA-Cleaned`、`Private (scripted)`、`Private (conversational)`。注：原始聚合 CSV 仓库需 HF 认证（HTTP 401），榜单综合排名与 Private 数据均来自极客公园/新浪财经公开报道核对。
8. **新浪财经（2026-12-22） / 极客公园（2026-12-23）公开报道**
   - 新浪财经：https://finance.sina.com.cn/tech/roll/2026-12-22/doc-inkezefv8237647.shtml
   - 极客公园：https://www.geekpark.net/news/375836
   - 核心披露：2026-12-18 公布榜单，`aispeech-ASR-pro-1212-hf` 综合 **4.70%**（62 个开放权重 #1、89 个全榜 #2）、未公开数据 **6.89%**（全榜 #1）、未公开自然对话 **11.41%**（全榜 #1）；单模型 `aispeech-ASR-1206-hf` 综合 **5.30%**（开放权重单模型 #2、入选 PARETO）；三大垂域落地规模数据。

## 二、视觉素材映射表

| 本地文件 | 来源 | 使用页 | 说明 |
| --- | --- | --- | --- |
| `research/figures/gen_cover_aispeech.png` | 自绘矢量概念图 (300DPI, 无文字) | Slide 1 | 声波经三级级联棱镜收束为高精度波峰 |
| `research/figures/chart_leaderboard_overview.png` | 自绘数据图 (300DPI) | Slide 3 | Public-7 / Private-2 / Full-9 口径闭环与 7 集逐集对比 |
| `research/figures/fig_sure_overview.png` | arXiv:2610.32198v2 Fig.2 原图 | Slide 7 | SURE-Tagger 轻量专家采证与证据融合管线 |
| `research/figures/fig_read_case.png` | arXiv:2606.04680v2 Fig.4 原图 | Slide 8 | READ 沿语音帧定位 `<Del>` 与同音/近音错词差异峰值 |
| `research/figures/fig_read_segment.png` | arXiv:2606.04680v2 Fig.2 原图 | Slide 8 | READ 分段共识与最小化声学差异组合示意 |
| `research/figures/fig_timuse_main.png` | arXiv:2610.34814v1 Fig.1 原图 | Slide 9 | TIMUSE 文本初始化掩码语义恢复与 CFM 重建总览 |
| `research/figures/chart_ablation_progression.png` | 自绘数据图 (300DPI) | Slide 10 | 5 阶段消融（URGENT24 & Public-7）与 11 集 RTFx 分布 |
