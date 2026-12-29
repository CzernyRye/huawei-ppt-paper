# AISpeech-ASR-Pro (`aispeech-ASR-pro-1212-hf`) — Architecture & Evaluation Report

## 1. Research Contributions & System Overview

`aispeech-ASR-pro-1212-hf` is a single-process English ASR ensemble (**20.39B** total parameters, **39.01 GiB** resident BF16 VRAM, **58.98 GiB** peak VRAM on an 80 GB A800). Its design integrates three core research contributions from SJTU X-LANCE and AISpeech:

- **Contribution 1 — Targeted Data Selection & Backbone Foundation ([SURE-Tagger](https://arxiv.org/abs/2610.32198), *arXiv:2610.32198*)**:
  Semi-structured speech representations with explicit acoustic, speaker, and environmental attributes power targeted English training data selection for our primary Audio-LLM backbone `AISpeech/aispeech-ASR-1206-hf` (SFT + READ-rewarded GSPO RL), anchoring Stage-1 agreement, Stage-3 forward NLL scoring, and the switchable `Audio-GER-2B-LoRA` judge.
- **Contribution 2 — Reference-Free Bidirectional Acoustic Grounding ([READ](https://arxiv.org/abs/2606.04680), *Interspeech 2026*)**:
  Rather than relying solely on forward ASR likelihoods $P_{\text{ASR}}(y \mid x)$ or text-only language models, **READ** (*Read What You Hear*) scores each candidate hypothesis in the reverse text-to-speech direction ($-\log P_{\text{TTS}}(x_{\text{tok}} \mid y)$) via `Fun-CosyVoice3-0.5B`. Extending READ into **Quad-Paradigm Bidirectional Bayes-READ** unifies length-calibrated forward NLLs from three heterogeneous ASR paradigms (Audio-LLM, CTC-LLM, AED) with reverse READ acoustic discrepancy inside a posterior-weighted Medoid-Pivot Word Confusion Network (WCN), reducing Public-7 WER from `4.21%` to `4.08%` and `URGENT2024` from `7.19%` to `6.35%`.
- **Contribution 3 — Decoupled Generative Speech Restoration as Acoustic Reference ([TIMUSE](https://arxiv.org/abs/2610.34814), *arXiv:2610.34814*)**:
  Under severe acoustic degradation (`snr_tfg < 5.0 dB`), discrete-token generative restoration models recover clean phonetic and harmonic structure via masked semantic token modeling and conditional flow matching, yet directly decoding ASR text from resynthesized audio suffers from a codebook resynthesis floor. Using the lightweight `native162m` architecture from the **TIMUSE / Dream-GSR** framework (`161.6M` `NativeAudioDLM` + Whisper-large-v3 encoder + SenSE CFM DiT + BigVGAN 24 kHz, `3.21 GiB` VRAM in pure PyTorch), we decouple **discriminative ASR decoding** (`nvidia/RE-USE`, `TF-GridNetV3`) from **generative acoustic grounding**: TIMUSE/Dream-GSR is never decoded into ASR text candidates and instead supplies the third acoustic reference manifold in **Tri-Token READ** (`0.35·orig + 0.40·RE-USE + 0.25·Dream-GSR`), eliminating generative hallucination while delivering verified net error reductions on `URGENT2024` (`6.26% -> 6.24%`) and `GigaSpeech-Cleaned` (`-7` errors) with `0.00s` clean-speech overhead.

### Full Pipeline Summary

1. **Multi-Paradigm Cascade ASR**: Fast Stage-1 agreement (`aispeech-ASR-1206-hf` + static-KV `thewhisper-large-v3-turbo`), Stage-2 noise-floor-guarded escalation (`ishiki-asr-1.0`), and Stage-3 multi-backbone fusion (`granite-speech-5.0-2b`, `parakeet-tdt-0.6b-v3`).
2. **Quad-Paradigm Bidirectional Bayes-READ**: Combines length-calibrated forward conditional NLLs from three ASR paradigms (`aispeech-ASR-1206-hf`, `granite-speech-5.0-2b`, `thewhisper-large-v3-turbo`, vectorized batched `lm_head`) with reverse generative text-to-speech acoustic discrepancy scoring from `Fun-CosyVoice3-0.5B` (**READ**), fused via a Medoid-Pivot Word Confusion Network (WCN).
3. **Discriminative Decoding + Generative Tri-Token Acoustic Grounding (RE-USE + TIMUSE / Dream-GSR)**:
   - *Discriminative enhancement for ASR decoding*: A zero-compile pure-Triton fused Mamba-1 implementation of `nvidia/RE-USE` (9.61M SEMamba, `0.5` observation adding) and `TF-GridNetV3` (`0.5` observation adding), gated on `snr_tfg < 8.0 dB` or `(snr_tfg < 10.0 dB ∧ dyn_db < 18.0 dB)`.
   - *Generative restoration for acoustic grounding*: Under severe noise (`snr_tfg < 5.0 dB` with candidate disagreement), a lightweight 161.6M `NativeAudioDLM` + layer-weighted Whisper-large-v3 encoder + SenSE CFM DiT + BigVGAN 24 kHz model from the **TIMUSE / Dream-GSR** framework (`models/dream_gsr_162m/`, pure-PyTorch wrapper, `3.21 GiB` VRAM) reconstructs clean acoustic structure. Rather than decoding ASR hypotheses directly from the resynthesized waveform (which can introduce discrete-token resynthesis errors), the restored audio is used **exclusively** as the third acoustic reference manifold in **Tri-Token READ**:
     $$\text{READ}_{\text{tri}}(y \mid x) = 0.35\,\text{READ}(y \mid x_{\text{orig}}) + 0.40\,\text{READ}(y \mid x_{\text{RE-USE}}) + 0.25\,\text{READ}(y \mid x_{\text{Dream-GSR}})$$
4. **Severe-Noise Switchable `Audio-GER-2B-LoRA` Judge**: A 158 MB `r=32` LoRA adapter (39.6M parameters) attached to the resident `aispeech-ASR-1206-hf` backbone (`0.00 GiB` extra base VRAM, `0.00s` clean latency overhead), activated strictly at `snr_tfg < 5.0 dB` with a `[0.70, 1.40]` length guard.

---

## 2. Evaluation Results & Architectural Progression

All evaluations were conducted on a dedicated NVIDIA A800-SXM4-80GB GPU with dataset-independent synthetic warmup and scored directly via the official Open ASR Leaderboard `normalizer.eval_utils.align_manifests` utility (pooled RTFx = total audio duration / total decoding time).

| Benchmark | Group | Base Cascade | +RE-USE & READ | +Bidir Bayes-READ | +Audio-GER LoRA | **Full (+Dream-GSR Tri-Token READ)** | RTFx |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: |
| **AMI-Cleaned** | Public 7 | 6.07% | 6.02% | 6.02% | 6.03% | **6.03%** (`4968/82348`) | 55.46x |
| **Earnings22-Cleaned** | Public 7 | 3.98% | 3.96% | 3.93% | 3.96% | **3.96%** (`609/15396`) | 24.98x |
| **GigaSpeech-Cleaned** | Public 7 | 6.66% | 6.65% | 6.65% | 6.65% | **6.65%** (`26400/397143`) | 50.11x |
| **SPGISpeech** | Public 7 | 1.51% | 1.52% | 1.52% | 1.52% | **1.52%** (`14706/968595`) | 149.82x |
| **URGENT2024** | Public 7 | 7.19% | 6.46% | 6.35% | 6.26% (`1161`) | **6.24%** (`1158/18545`) | 9.42x |
| **Monsoon (en-IN)** | Public 7 | 2.73% | 2.70% | 2.72% | 2.72% | **2.72%** (`1329/48869`) | 81.66x |
| **VoxPopuli-AA** | Public 7 | 1.36% | 1.34% | 1.34% | 1.34% | **1.34%** (`239/17781`) | 63.83x |
| **Public 7 Average** | **Official** | `4.21%` | `4.09%` | `4.08%` | `4.07%` | **`4.07%` (`4.066%`)** | **`81.63x` (pooled)** |
| **LibriSpeech `test.clean`** | Extra | 0.89% | 0.90% | 0.89% | 0.89% | **0.89%** (`474/53000`) | 118.91x |
| **LibriSpeech `test.other`** | Extra | 1.81% | 1.81% | 1.81% | 1.81% | **1.81%** (`956/52841`) | 67.83x |
| **Test 9 Average** | **9-Split** | `3.57%` | `3.49%` | `3.47%` | `3.47%` | **`3.46%` (`3.463%`)** | **`69.11x` (macro)** |
| **URGENT2024-Clean** | Extra | 3.79% | 3.74% | 3.74% | 3.74% | **3.74%** (`693/18545`) | 72.20x |
| **VoiceCodeBench** | Coding | — | 5.77% (`data_utils`) | 5.49% (`data_utils`) | 5.48% (`data_utils`) | **4.42% (`align_manifests`) / 5.48% (`data_utils`)** | 47.79x |

### Effect of Tri-Token Generative Acoustic Grounding (`Dream-GSR native162m`)

- **Severe-noise error reduction**: Adding `Dream-GSR native162m` strictly as the third READ acoustic reference manifold reduces word errors on `URGENT2024` (`1,161 -> 1,158` errors under `align_manifests`, `6.26% -> 6.24%`) and `GigaSpeech-Cleaned` (`26,400/397,143` under `align_manifests`, `-7` word errors vs pre-Dream-GSR), with zero regression on `AMI-Cleaned` (`4,968/82,348` under `align_manifests`, `6.03%`).
- **Zero clean-speech latency overhead**: Because the `< 5.0 dB` SNR gate never triggers on clean splits (`LibriSpeech`, `SPGISpeech`, `VoxPopuli`, `Monsoon`, `Earnings22`, `URGENT2024-Clean`), clean-domain latency and accuracy remain completely unchanged.

---

## 3. Standalone Execution

```bash
python run_eval.py \
  --model_id . \
  --manifest_model_id AISpeech/aispeech-ASR-pro-1212-hf \
  --dataset_path hf-audio/open-asr-leaderboard \
  --dataset urgent2024 \
  --split test \
  --device 0
```

---

## 4. References

```bibtex
@article{peng2026suretagger,
  title         = {SURE-Tagger: Structured Speech Representations for Compositional Evaluation and Targeted Data Selection},
  author        = {Peng, Jing and Wang, Huifei and Chen, Weihan and Gao, Shuo and Zhang, Bicheng and Du, Junhao and Li, Hanqi and Liu, Chaolei and Wen, Wen and Liu, Tao and Li, Xu and Xi, Yu and Wang, Shuai and Yu, Kai},
  journal       = {arXiv preprint arXiv:2610.32198},
  year          = {2026},
  eprint        = {2610.32198},
  archivePrefix = {arXiv},
  primaryClass  = {cs.SD},
  url           = {https://arxiv.org/abs/2610.32198}
}

@inproceedings{li2026read,
  title     = {Read What You Hear: Reference-Free Hypotheses Evaluation with Acoustic Discrepancy},
  author    = {Li, Zhihan and Wang, Hankun and Guo, Yiwei and Li, Bohan and Chen, Xie and Yu, Kai},
  booktitle = {Proc. Interspeech},
  year      = {2026},
  eprint    = {2606.04680},
  archivePrefix = {arXiv},
  primaryClass  = {eess.AS},
  url       = {https://arxiv.org/abs/2606.04680}
}

@article{guo2026timuse,
  title     = {TIMUSE: Text-Initialized Masked Semantic Token Modeling for Universal Speech Enhancement},
  author    = {Guo, Yiwei and Qiu, Hao and Ye, Mohan and Deng, Zhijie and Chen, Zehua and Yu, Kai},
  journal   = {arXiv preprint arXiv:2610.34814},
  year      = {2026},
  eprint    = {2610.34814},
  archivePrefix = {arXiv},
  primaryClass  = {eess.AS},
  url       = {https://arxiv.org/abs/2610.34814}
}
```
