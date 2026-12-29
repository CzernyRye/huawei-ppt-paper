---
license: other
license_name: apache-2.0-and-cc-by-4.0-and-mit-and-nsclv1
license_link: LICENSE
base_model:
- AISpeech/aispeech-ASR-1206-hf
- TheStageAI/thewhisper-large-v3-turbo
- ishiki-labs/ishiki-asr-1.0
- ibm-granite/granite-speech-5.0-2b
- wyz/tfgridnet_for_urgent24
- nvidia/RE-USE
- FunAudioLLM/Fun-CosyVoice3-0.5B
pipeline_tag: automatic-speech-recognition
language:
- en
tags:
- speech-recognition
- asr
- ensemble
- speech-enhancement
- generative-speech-restoration
- acoustic-grounding
- open-asr-leaderboard
metrics:
- wer
---

# aispeech-ASR-pro-1212-hf

An English automatic speech recognition ensemble built on three research works from SJTU X-LANCE and
AISpeech: targeted training data selection via [SURE-Tagger](https://arxiv.org/abs/2610.32198) (*Structured
Speech Representations for Compositional Evaluation and Targeted Data Selection*, powering the primary
[AISpeech/aispeech-ASR-1206-hf](https://huggingface.co/AISpeech/aispeech-ASR-1206-hf) backbone), bidirectional
acoustic grounding via [READ](https://arxiv.org/abs/2606.04680) (*Read What You Hear: Reference-Free
Hypotheses Evaluation with Acoustic Discrepancy*), and generative speech restoration acoustic reference
modeling via [TIMUSE](https://arxiv.org/abs/2610.34814) (*Text-Initialized Masked Semantic Token Modeling for
Universal Speech Enhancement*, lightweight `native162m` variant). **This is an ensemble**: please flag it as
one wherever it is listed.

- **Architecture and size.** Single-process ensemble of 8 resident models plus a switchable 158 MB LoRA
  adapter (`20.39B` total parameters across `AISpeech/aispeech-ASR-1206-hf`,
  `TheStageAI/thewhisper-large-v3-turbo`, `ishiki-labs/ishiki-asr-1.0`, `ibm-granite/granite-speech-5.0-2b`,
  `wyz/tfgridnet_for_urgent24`, `nvidia/RE-USE`, `FunAudioLLM/Fun-CosyVoice3-0.5B`, and
  `TIMUSE / Dream-GSR native162m`).
- **Precision and footprint.** bfloat16 inference in a single Python 3.12 process (`39.01 GiB` resident
  VRAM, `58.98 GiB` peak VRAM on an 80 GB A800). Ships with a pure-Triton fused Mamba-1 kernel for
  `nvidia/RE-USE` and a pure-PyTorch wrapper for `TIMUSE / Dream-GSR native162m`, requiring no custom CUDA
  extension builds.
- **Scope.** English short-form and chunked audio, measured. See [Limitations](#limitations) before using it
  for anything else.

## Open ASR Leaderboard results (NVIDIA A800-SXM4-80GB)

Measured on a dedicated **NVIDIA A800-SXM4-80GB** GPU using `run_eval.py` in bfloat16 with `batch_size=256`,
`chunk_size=1024`, dataset-independent synthetic warmup (`warmup_steps=1`), per-utterance algorithmic routing
(no cross-utterance statistics or dataset-name branching), and the official Open ASR Leaderboard English
normalizer and compound-aligned WER scorer (`normalizer.eval_utils.align_manifests`). RTFx depends on the GPU:
compare it only with numbers measured on an A800-80GB.

| Dataset | WER (%) | RTFx |
| --- | ---: | ---: |
| AMI-Cleaned | 6.03 | 55.46 |
| Earnings22-Cleaned-AA-chunked | 3.96 | 24.98 |
| GigaSpeech-Cleaned | 6.65 | 50.11 |
| SPGISpeech | 1.52 | 149.82 |
| URGENT2024 | 6.24 | 9.42 |
| Voice Arena Monsoon en-IN | 2.72 | 81.66 |
| VoxPopuli-AA-Cleaned | 1.34 | 63.83 |
| **Average (7 public default splits)** | **4.07** | **81.63** |
| LibriSpeech `test.clean` | 0.89 | 118.91 |
| LibriSpeech `test.other` | 1.81 | 67.83 |
| URGENT2024-Clean | 3.74 | 72.20 |
| VoiceCodeBench (compound-aligned WER) | 4.42 | 47.79 |

Averages are plain means of the per-set WERs (`4.066%`, rounded `4.07%` on the 7 public default splits;
`3.463%` including LibriSpeech `test.clean` and `test.other`), matching the leaderboard's scoring utility; the
summary RTFx (`81.63`) is pooled across the 7 public splits (`154.57` hours of audio decoded in `113.62`
minutes; macro-mean RTFx is `62.18`). On VoiceCodeBench, standard `data_utils` WER is `5.48%` (compound-aligned
`4.42%`; CTEM entity-match requires the pinned external verifier judge).

Earnings22-Cleaned-AA-chunked ships 341 chunks that merge into 6 calls, and it is scored per call, as the
leaderboard does. Raw manifests for all 11 splits are bundled under `eval_results/` and summarized in
`system.json` and [docs/TECHNICAL_REPORT.md](docs/TECHNICAL_REPORT.md).

## Research contributions

Beyond multi-backbone ASR ensembling, this system brings together three complementary research works from
SJTU X-LANCE and AISpeech spanning **targeted data selection**, **reference-free hypothesis verification**,
and **severely degraded speech acoustic grounding**:

1. **Structured Speech Representations for Targeted Data Selection — [SURE-Tagger](https://arxiv.org/abs/2610.32198) (*arXiv:2610.32198*).**
   - *Scientific problem.* Large-scale speech curation and multi-domain ASR adaptation suffer from inconsistent
     attribute coverage across acoustic environments, speaker traits, and lexical domains when relying on
     unstructured captions or uniform sampling.
   - *Method.* **SURE-Tagger** constructs semi-structured speech representations with explicit acoustic,
     paralinguistic, and environmental attribute values and abstention mechanisms, enabling compositional
     evaluation and targeted training data selection.
   - *System realization.* Our primary Audio-LLM backbone,
     [AISpeech/aispeech-ASR-1206-hf](https://huggingface.co/AISpeech/aispeech-ASR-1206-hf), is trained via
     full-parameter SFT on English speech curated with SURE-Tagger followed by GSPO reinforcement learning
     with READ reward signals (`4.74%` single-model Public-7 WER). Within this ensemble, it anchors Stage-1
     fast agreement, Stage-3 Audio-LLM decoding and forward NLL scoring, and hosts the switchable
     `Audio-GER-2B-LoRA` adapter.

2. **Reference-Free Bidirectional Acoustic Grounding — [READ](https://arxiv.org/abs/2606.04680) (*Interspeech 2026*).**
   - *Scientific problem.* Conventional ASR ensembles rely on forward recognition posteriors $P_{\text{ASR}}(y \mid x)$
     or text-only language models, which share discriminative blind spots under noise, accents, and
     homophones.
   - *Method.* **READ** (*Read What You Hear*) evaluates candidate transcriptions directly in the reverse
     generative direction using a pre-trained speech synthesis model, scoring $-\log P_{\text{TTS}}(x_{\text{tok}} \mid y)$
     to measure fine-grained acoustic discrepancy between each text hypothesis and the observed speech
     tokens without ground-truth references or task-specific retraining.
   - *System realization & empirical impact.* We extend READ into **Quad-Paradigm Bidirectional Bayes-READ**,
     combining length-calibrated forward conditional NLLs from three heterogeneous ASR paradigms (Audio-LLM,
     CTC-LLM, AED) with reverse `Fun-CosyVoice3-0.5B` READ acoustic grounding across raw and enhanced audio
     manifolds inside a posterior-weighted Medoid-Pivot Word Confusion Network (WCN). Incorporating READ and
     speech enhancement reduces Public-7 WER from `4.21%` to `4.09%`, and extending to Bidirectional
     Bayes-READ further lowers `URGENT2024` from `6.46%` to `6.35%` and Public-7 WER to `4.08%`.

3. **Decoupled Generative Speech Restoration for Acoustic Grounding — [TIMUSE](https://arxiv.org/abs/2610.34814) (*arXiv:2610.34814*).**
   - *Scientific problem.* Generative speech restoration models recover clean harmonic and phonetic structure
     under severe acoustic degradations (`SNR < 5 dB`) via masked semantic token modeling and conditional flow
     matching, but feeding discrete-token resynthesized waveforms directly into ASR decoders can introduce
     resynthesis substitutions and hallucination artifacts.
   - *Method.* We deploy the lightweight `native162m` restoration architecture from the **TIMUSE / Dream-GSR**
     framework (`161.6M` `NativeAudioDLM` + layer-weighted Whisper-large-v3 encoder + 9,000-step fine-tuned
     SenSE CFM DiT + BigVGAN 24 kHz, `3.21 GiB` VRAM in pure PyTorch) in a **Discriminative Decoding +
     Generative Acoustic Grounding** decoupling paradigm. Discriminative enhancers (`nvidia/RE-USE`,
     `TF-GridNetV3`) supply ASR decoding views, whereas TIMUSE/Dream-GSR is **never decoded into ASR text
     candidates** and instead serves exclusively as the third acoustic reference manifold in **Tri-Token READ**
     strictly on severely degraded speech (`snr_tfg < 5.0 dB` with candidate disagreement):
     $$\text{READ}_{\text{tri}}(y \mid x) = 0.35\,\text{READ}(y \mid x_{\text{orig}}) + 0.40\,\text{READ}(y \mid x_{\text{RE-USE}}) + 0.25\,\text{READ}(y \mid x_{\text{Dream-GSR}})$$
   - *Empirical impact.* This decoupling avoids generative transcription hallucinations while yielding verified
     net word-error reductions on both `URGENT2024` (`6.26% -> 6.24%`, `1,161 -> 1,158` errors; `-0.95%`
     absolute / `-13.2%` relative vs the `7.19%` base cascade) and `GigaSpeech-Cleaned` (`-7` word errors),
     with `0.00s` overhead on clean evaluation splits.

## Architecture

The engine (`ProAW5PlusEngine`) routes and scores each utterance independently (no cross-utterance statistics,
batch-level normalization, or dataset-name branching) through a three-stage cascade:

1. **Stage 1 — Dual-Paradigm Agreement Gate.** Runs [AISpeech/aispeech-ASR-1206-hf](https://huggingface.co/AISpeech/aispeech-ASR-1206-hf)
   and a static-KV-cache greedy implementation of `TheStageAI/thewhisper-large-v3-turbo`. Utterances whose
   normalized hypotheses match exit immediately.
2. **Stage 2 — Acoustic Noise-Floor Guarded Escalation.** Disagreements run `ishiki-labs/ishiki-asr-1.0`.
   Two-of-three agreements exit unless an acoustic noise-floor guard triggers (`dyn_db < 18 dB`, length
   `>= 3` words, and inline `snr_tfg < 10 dB`).
3. **Stage 3 — Quad-Paradigm Bidirectional Bayes-READ & Dual-Path Restoration.**
   - **Discriminative enhancement for ASR decoding views.** When `snr_tfg < 8.0 dB` or
     `(snr_tfg < 10.0 dB and dyn_db < 18.0 dB)`, noisy waveforms are enhanced with `nvidia/RE-USE` (9.61M
     SEMamba, `0.5` observation adding) and `wyz/tfgridnet_for_urgent24` (TF-GridNetV3, `0.5` observation
     adding) to produce multi-view ASR candidate hypotheses across `aispeech-ASR-1206-hf`, `ishiki-asr-1.0`,
     `parakeet-tdt-0.6b-v3`, `granite-speech-5.0-2b`, and `thewhisper-large-v3-turbo`.
   - **Generative restoration for acoustic grounding (TIMUSE / Dream-GSR `native162m`).** Under severe noise
     (`snr_tfg < 5.0 dB` with candidate disagreement), a lightweight 161.6M `NativeAudioDLM` + layer-weighted
     Whisper-large-v3 encoder + SenSE CFM DiT + BigVGAN 24 kHz restorer (`models/dream_gsr_162m/`,
     `3.21 GiB` VRAM) reconstructs clean acoustic structure. Rather than decoding ASR text from resynthesized
     waveforms (which can introduce discrete-token resynthesis errors), the restored waveform is used
     exclusively as the third acoustic reference manifold in **Tri-Token READ**:
     $$\text{READ}_{\text{tri}}(y \mid x) = 0.35\,\text{READ}(y \mid x_{\text{orig}}) + 0.40\,\text{READ}(y \mid x_{\text{RE-USE}}) + 0.25\,\text{READ}(y \mid x_{\text{Dream-GSR}})$$
   - **Quad-Paradigm Bidirectional Bayes-READ & Medoid-Pivot WCN.** Unifies length-calibrated forward
     conditional NLLs from three ASR paradigms (`aispeech-ASR-1206-hf`, `granite-speech-5.0-2b`,
     `thewhisper-large-v3-turbo`, vectorized batched `lm_head`) with reverse text-to-speech acoustic
     discrepancy scoring from `FunAudioLLM/Fun-CosyVoice3-0.5B` (**READ**), fused via a
     bidirectional-posterior-weighted Medoid-Pivot Word Confusion Network (WCN). READ is skipped without loss
     on unanimous Stage-3 units.
   - **Severe-noise multimodal error correction (`Audio-GER-2B-LoRA`).** A switchable `r=32` LoRA adapter
     (`models/audio_ger_2b_lora/`) attached directly onto the resident `aispeech-ASR-1206-hf` backbone
     (`0.00 GiB` additional base VRAM) activates strictly at `snr_tfg < 5.0 dB` with a `[0.70, 1.40]` length
     guard to propose an audio-grounded consensus candidate.

## Usage

### Evaluation CLI

```bash
python run_eval.py \
  --model_id . \
  --manifest_model_id AISpeech/aispeech-ASR-pro-1212-hf \
  --dataset_path hf-audio/open-asr-leaderboard \
  --dataset urgent2024 \
  --split test \
  --device 0
```

### Python API

```python
import sys
import soundfile as sf
import numpy as np

sys.path.insert(0, "src")
sys.path.insert(0, "vendor/open_asr_leaderboard")

from aispeech_pro import ProAW5PlusEngine

engine = ProAW5PlusEngine(repo_root=".", device="cuda:0", batch_size=64)
wav, sr = sf.read("sample.wav", dtype="float32")
if wav.ndim == 2:
    wav = wav.mean(axis=0) if (wav.shape[0] <= 8 and wav.shape[1] > wav.shape[0]) else wav.mean(axis=-1)
assert sr == 16000
texts, info = engine.transcribe([np.asarray(wav, dtype=np.float32)])
print(texts[0])
```

## Implementation and packaging details

- **Zero-compile `nvidia/RE-USE` runtime.** `src/aispeech_pro/reuse_enhancer.py` replaces external
  `mamba-ssm` / `causal-conv1d` CUDA extensions with a self-contained FP32-register Triton selective-scan
  kernel and loads all 1,416 checkpoint tensors `strict=True`.
- **Self-contained `TIMUSE / Dream-GSR native162m` wrapper.** `src/aispeech_pro/dream_gsr_restorer.py`
  runs the 161.6M `NativeAudioDLM`, Whisper-large-v3 encoder (BF16), 9,000-step fine-tuned SenSE CFM DiT,
  and BigVGAN 24 kHz vocoder in pure PyTorch with zero external package dependencies (`3.21 GiB` VRAM,
  `0.00s` overhead on clean splits where `snr_tfg >= 5.0 dB`).
- **Switchable `Audio-GER-2B-LoRA` adapter.** Trained on public English training splits (GigaSpeech-XL +
  CommonVoice-20 train, checked for zero overlap with evaluation test splits) and disabled by default during
  standard decoding (`disable_adapter_layers()`).
- **Standalone verification.** Verified offline (`HF_HUB_OFFLINE=1 HF_DATASETS_OFFLINE=1`, unset
  `PYTHONPATH`) from outside the repository tree.

## Limitations

- **Ensemble footprint.** Resident BF16 memory is `39.01 GiB` (`58.98 GiB` peak at `batch_size=256`); an
  80 GB GPU (A800/A100/H100/H200) is recommended for full-batch evaluation.
- **English only, as measured.** No non-English language was evaluated; assume degraded performance outside
  English.
- **Long-form audio.** Handled via chunking (as in the Earnings22 protocol) or energy-based windowing
  (`long_s` / `window_s`); no dedicated long-form diarization or timestamp alignment is provided.
- **Benchmark means are not deployment accuracy.** URGENT2024 evaluates severely degraded speech and
  Earnings22 aggregates 6 calls; neither predicts a particular production domain.
- **Not bit-reproducible across batch sizes or GPU kernels.** While routing, enhancement, and scoring use no
  cross-utterance statistics, batched BF16 decoding and variable-length padding across ensemble members (e.g.,
  Qwen3-ASR, Parakeet-TDT, and Granite Conformer) are not bit-identical across batch groupings: individual
  low-SNR boundary utterances can differ by a word between single-utterance and mixed-batch runs, with
  per-dataset WER differences expected within ~0.05 points.
- **Timestamps, diarization, and streaming** are not provided.

## License and attribution

This repository combines components under multiple licenses; see [LICENSE](LICENSE) (which bundles the full
license texts, including the NVIDIA Source Code License) and `models/manifest.json` for full per-component
attribution:

- `AISpeech/aispeech-ASR-1206-hf`, `Audio-GER-2B-LoRA`, `FunAudioLLM/Fun-CosyVoice3-0.5B`,
  `ibm-granite/granite-speech-5.0-2b`: Apache-2.0.
- `TheStageAI/thewhisper-large-v3-turbo`: CC-BY-4.0 (fine-tuned from `openai/whisper-large-v3-turbo`, MIT).
- `wyz/tfgridnet_for_urgent24`: CC-BY-4.0.
- `ishiki-labs/ishiki-asr-1.0`: CC-BY-4.0 (and bundled upstream notices).
- `nvidia/RE-USE`: NVIDIA Source Code License (`NSCLv1`, non-commercial; full text in [LICENSE](LICENSE) and
  `models/reuse/LICENSE`).
- `TIMUSE / Dream-GSR native162m`: Apache-2.0 / MIT (`NativeAudioDLM` and SenSE CFM under Apache-2.0;
  OpenAI Whisper-large-v3 encoder and NVIDIA BigVGAN under MIT).

## Citation

If you use this system or its data selection, acoustic grounding, and generative speech restoration
components in your work, please cite:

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
  title         = {Read What You Hear: Reference-Free Hypotheses Evaluation with Acoustic Discrepancy},
  author        = {Li, Zhihan and Wang, Hankun and Guo, Yiwei and Li, Bohan and Chen, Xie and Yu, Kai},
  booktitle     = {Proc. Interspeech},
  year          = {2026},
  eprint        = {2606.04680},
  archivePrefix = {arXiv},
  primaryClass  = {eess.AS},
  url           = {https://arxiv.org/abs/2606.04680}
}

@article{guo2026timuse,
  title         = {TIMUSE: Text-Initialized Masked Semantic Token Modeling for Universal Speech Enhancement},
  author        = {Guo, Yiwei and Qiu, Hao and Ye, Mohan and Deng, Zhijie and Chen, Zehua and Yu, Kai},
  journal       = {arXiv preprint arXiv:2610.34814},
  year          = {2026},
  eprint        = {2610.34814},
  archivePrefix = {arXiv},
  primaryClass  = {eess.AS},
  url           = {https://arxiv.org/abs/2610.34814}
}
```
