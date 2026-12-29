# TIMUSE 论文研究来源台账

- **论文标题**：*TIMUSE: Text-Initialized Masked Semantic Token Modeling for Universal Speech Enhancement*
- **作者**：Yiwei Guo, Hao Qiu, Mohan Ye, Zhijie Deng*, Zehua Chen, Kai Yu*
- **单位**：上海交通大学计算机学院（X-LANCE Lab）；清华大学计算机科学与技术系；江苏省语言计算重点实验室
- **发表时间**：2026 年 10 月 26 日（preprint）
- **arXiv**：`arXiv:2610.34814v1`
  - 摘要页：https://arxiv.org/abs/2610.34814
  - HTML 版：https://arxiv.org/html/2610.34814v1
  - PDF 缓存：`research/paper_2610.34814v1.pdf`
  - 项目主页与 Demo：https://cantabile-kwok.github.io/timuse/
- **原始图表来源**：
  - `fig1_timuse_overview.png`：自 arXiv HTML (`figures/main.drawio.png`, 2423×1398) 提取，展示 TIMUSE 两阶段架构总览。
  - `fig2_cer_gains_severity.png`：自 PDF 第 4 页矢量图（350–400 DPI 裁剪）提取，展示 6 类退化与严重度下文本初始化带来的 CER 增益（含 95% 置信区间误差棒）。
- **基准与评测协议**：
  - **URGENT 2026** Track 1 非盲测试集（1023 条多语种仿真对；OWSM-v3.1-EBF 算 CAcc，RawNet3 算 SpkSim）。
  - **AATC 2025** 测试集（300 条中英真实/退化对；无干净文本，采用同款 ASR 生成伪真值报告 pCAcc）。
- **下游工业化落地参考**（来自仓库 `02-aispeech-asr-insight` 已缓存一手资料）：
  - `AISpeech/aispeech-ASR-pro-1212-hf` Technical Report（20.39B）：轻量化 `Dream-GSR native162m`（161.6M `NativeAudioDLM` + Whisper-lv3 + SenSE CFM + BigVGAN 24 kHz，纯 PyTorch 3.21 GiB 显存）严格解耦为低信噪比（`SNR < 5 dB`）Tri-Token READ 的第三声学参考流形，零幻觉净降错且清洁语音 `0.00s` 额外开销。
