# TIMUSE 论文深度洞察 — 12 页 PPT 规划（汇报版 · 无演讲稿）

- **交付物**：`04-timuse-insight/TIMUSE_论文深度洞察.pptx`（16:9 原生可编辑，`notes_chars == 0`）
- **视觉体系**：华为汇报版白底极简风（`#C7000B` 克制红 + `#1F3A5F` 深海军蓝 + 无阴影扁平细线框 + 顶右三段章导航 + 底红条观点栏）

| 页码 | 章节 | 标题（单行判断句） | 核心视觉载体 | 关键信息 / 证据 |
| --- | --- | --- | --- | --- |
| 01 | 封面 | TIMUSE 论文深度洞察：文本扩散语言模型驱动的通用语音增强新范式 | `cover_timuse_visual.png` 矢量封面 + 3 徽章 | arXiv:2610.34814v1 · 上交×清华 · 12/12 全胜 / OVRL 3.225 / RTF 0.104 |
| 02 | 摘要 | 核心结论与报告脉络：语义扩散破局质量与保真跷跷板 | 核心论断卡 + 3 章节卡片 + 4 KPI 卡 | 01 洞察分析 / 02 技术解构 / 03 实证与落地 |
| 03 | 洞察分析 | 离散语音增强深陷质量—保真跷跷板，极端退化急需语言先验 | 左栏实证证据 + 右栏 4 张编号挑战卡 | AnyEnhance CAcc 53.51% / UniSE 59.22%；声学负担、单向视野、先验缺失 |
| 04 | 洞察分析 | 从连续回归到文本初始化掩码扩散，四代 USE 范式全面对比 | 四代范式对比矩阵表 + 双向语境优势卡 | BSRNN-Flow/UniPASE vs AnyEnhance/UniSE vs SenSE vs TIMUSE |
| 05 | 技术解构 | 两阶段解耦总览：语义修复专注内容，流匹配重建锁住音色 | 原图 `fig1_timuse_overview.png` + 分工卡片 | Stage 1 16 kHz (2步MGM) → Stage 2 24 kHz (8步CFM)；RTF=0.104 |
| 06 | 技术解构 | 阶段一核心：多层 Whisper 融合与 Dream-7B LoRA 掩码建模 | 原生架构图 + Eq.(1)–(3) 调度曲线/步骤卡 | Softmax全层融合、S³(4096@50Hz)、LoRA r=64(162M)、0.15~0.95 余弦掩码 |
| 07 | 技术解构 | 阶段二核心：Token-Only CFG 保音色，在线退化课程提鲁棒 | 左栏 Eq.(4)–(5) 机制卡 + 右栏数据配比/课程 | 空分支保留 M (γ=0.5)+BigVGAN；EN66:ZH11:MLS22；50k→100k 两阶段 |
| 08 | 实证与落地 | URGENT 2026 系统级大考：离散范式确立质量—保真新前沿 | `chart_urgent_tradeoff.png` + Table 1 精简表 | 离散组 5/6 第一，BAK/OVRL/NISQA 全场第一；诚实对比 UniPASE |
| 09 | 实证与落地 | 控变量公平对决：AATC 2025 与 URGENT 2026 斩获 12/12 全胜 | `chart_controlled_comparison.png` + Table 2 双表 | AATC pCAcc +7.46pp/SpkSim +0.140；URGENT +5.80pp/+0.117 |
| 10 | 实证与落地 | 消融层级与退化分析：极端失真下文本先验释放定向红利 | `chart_ablation_hierarchy.png` + 原图 `fig2_cer_gains_severity.png` | 语义>声学(+9.33pp)、MGM>AR(+5.99pp)、DLM初始化(+1.78pp)+95%CI |
| 11 | 实证与落地 | 思必驰工业落地：轻量化 Dream-GSR 解耦防幻觉赋能 ASR 榜首 | 原生工业解耦架构图 + 关键指标卡 | native162m (3.21 GiB) → Tri-Token READ (SNR<5dB)，0.00s 清洁开销 |
| 12 | 实证与落地 | 方法边界、算力权衡与三阶段通用语音信号处理演进路线 | 左栏 3 项局限 + 右栏 3 阶段路线图 | 7B 显存、10s 非流式、码本上限；离线修复→解耦防幻觉→指令统一模型 |
