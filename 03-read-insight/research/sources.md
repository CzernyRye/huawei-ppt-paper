# READ 论文研究来源台账

- **论文标题**：*Read What You Hear: Reference-Free Hypotheses Evaluation with Acoustic Discrepancy*
- **作者**：Zhihan Li, Hankun Wang, Yiwei Guo, Bohan Li, Xie Chen, Kai Yu*
- **单位**：上海交通大学 X-LANCE Lab；教育部人工智能重点实验室；江苏省语言计算重点实验室
- **发表会议**：Interspeech 2026（已录用）
- **arXiv**：`arXiv:2606.04680v2`（v1: 2026-06-03，v2: 2026-10-28）
  - 摘要页：https://arxiv.org/abs/2606.04680
  - HTML 版：https://arxiv.org/html/2606.04680v2
  - PDF 缓存：`research/paper_2606.04680v2.pdf`
- **原始图表来源**：
  - `fig1_taxonomy.png`：自 PDF 第 1 页矢量图（300 DPI 裁剪）提取，展示参考/无参考/假设精炼评估谱系中 READ 的定位。
  - `fig2_segment_level.png`：自 arXiv HTML (`segment_level.png`) 提取，展示争议/共识区间切分与片段级 READ 融合流程。
  - `fig3_scatter_corr.png`：对比 HTML `scatter_plot.png` 与 PDF 第 3 页 300 DPI 裁剪后选用更清晰高分辨率版本，展示 Clean / 20 dB / 10 dB / 0 dB 四条件相关性。
  - `fig4_case_locality.png`：自 arXiv HTML (`case.png`) 提取，展示 SPGISpeech 案例中 Qwen2.5-Omni 与 Whisper medium 的帧级 READ 差异峰值定位。
- **下游工业化落地参考**（来自仓库 `02-aispeech-asr-insight` 已缓存一手资料）：
  - `AISpeech/aispeech-ASR-1206-hf` Model Card（2.04B）：READ 作为 GSPO 强化学习复合奖励信号。
  - `AISpeech/aispeech-ASR-pro-1212-hf` Technical Report（20.39B）：使用 `Fun-CosyVoice3-0.5B` 扩展为 Quad-Paradigm Bidirectional Bayes-READ 及低信噪比 Tri-Token READ，助力公开 9 集平均 WER 降至 4.70%。
- **资助信息**：中国国家自然科学基金 NSFC（No. 92370206）。
