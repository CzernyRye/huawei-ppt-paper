# SURE-Tagger 论文洞察 PPT — 来源索引与素材台账

> 核验与访问日期：2026年12月29日

## 一、核心一手文献

- **标题**：*SURE-Tagger: Structured Speech Representations for Compositional Evaluation and Targeted Data Selection*
- **作者**：Jing Peng\*, Huifei Wang\*, Weihan Chen\*, Shuo Gao, Bicheng Zhang, Junhao Du, Hanqi Li, Chaolei Liu, Wen Wen, Tao Liu, Xu Li, Yu Xi, Shuai Wang, Kai Yu†
- **单位**：上海交通大学 X-LANCE Lab（教育部人工智能重点实验室、江苏省语言计算重点实验室）、思必驰（AISpeech Ltd.）、深圳大学、独立研究者、南京大学
- **会议状态**：Under review / ICLR 2027（arXiv:2610.32198v2，2026年10月26日修订；v1 2026年10月23日）
- **链接**：
  - 摘要页：https://arxiv.org/abs/2610.32198
  - PDF 原文：https://arxiv.org/pdf/2610.32198 （本地缓存 `research/paper_2610.32198v2.pdf`）
  - HTML 版本：https://arxiv.org/html/2610.32198v2
  - 开源仓库：https://github.com/PigeonDan1/sure-tagger
- **产业落地佐证**：
  - `AISpeech/aispeech-ASR-pro-1212-hf`（Hugging Face）：https://huggingface.co/AISpeech/aispeech-ASR-pro-1212-hf （其主干 `AISpeech/aispeech-ASR-1206-hf` 使用 SURE-Tagger 筛选英文语料进行全参 SFT + GSPO 强化学习，单模型 Public-7 WER 达 4.74%）。
- **方法论参考仓库**：
  - `jackylk/huawei-ppt-skills`：https://github.com/jackylk/huawei-ppt-skills （遵循 `huawei-editable-ppt`、`huawei-challenge-ppt`、`huawei-imagegen-ppt` 汇报版规范）。

## 二、视觉素材映射表

| 本地文件 | 类型 | 原始出处 | 使用页码 | 说明 |
| --- | --- | --- | --- | --- |
| `research/figures/fig1_motivation.png` | 论文原图 (1591×788) | arXiv:2610.32198v2 Figure 1 | Slide 3 | 自由文本 Caption 歧义 vs SURE-Tagger 半结构化 Schema |
| `research/figures/fig2_schema_state.png` | 论文原图 (1582×687) | arXiv:2610.32198v2 Figure 2 | Slide 6 | 轻量专家观测、证据融合裁决与组合评测总览 |
| `research/figures/fig3_tag_bench.png` | 论文原图 (2030×540) | arXiv:2610.32198v2 Figure 3 | Slide 7 | Tag-Bench 智能体可控合成与真实录音融合管线 |
| `research/figures/fig4_rps_radar.png` | 论文PDF 300DPI裁图 (1525×707) | arXiv:2610.32198v2 PDF Page 6, Figure 4 | Slide 8 | Real vs Synthetic 29轴 RPS 雷达图对比 |
| `research/figures/fig5_mds_space.png` | 论文原图 (1800×1041) | arXiv:2610.32198v2 Figure 5 | Slide 9 | 10 数据集 1,000 条样本在属性空间的 MDS 重叠分布 |
| `research/figures/fig6_hotwer.png` | 论文原图 (1280×424) | arXiv:2610.32198v2 Figure 6 | Slide 9 | 单条件与多条件组合下 3 款 ASR 模型 WER 热力图 |
| `research/figures/chart_finetune_1h.png` | 自绘数据图 (300DPI) | 论文 Table 3a & Table 27 | Slide 10 | 1h 预算下 Qwen3-ASR-1.7B 与 Whisper-small 微调对比 |
| `research/figures/chart_null_ablation.png` | 自绘数据图 (300DPI) | 论文 Table 12 & Table 13 | Slide 11 | 各层显式 null 拒答率与 null 计分策略消融 |
| `research/figures/gen_cover_visual.png` | AI 概念插图 (无文字) | 内置 ImageGen 生成 | Slide 1 | 声波经棱镜转化为 5 层结构化矩阵（华为红灰蓝配色） |
| `research/figures/gen_flywheel_visual.png` | AI 概念插图 (无文字) | 内置 ImageGen 生成 | Slide 12 | 四节点闭环数据飞轮图标（白底极简矢量风） |
