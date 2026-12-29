---
license: apache-2.0
base_model: Musci-research/Musci-ASR-qwen-1019
pipeline_tag: automatic-speech-recognition
library_name: transformers
language:
- en
tags:
- speech-recognition
- asr
- qwen3-asr
- gspo
- reinforcement-learning
metrics:
- wer
---

# aispeech-ASR-1206-hf

An English speech recognition model in the Transformers-native Qwen3-ASR format. It is fine-tuned from
[Musci-ASR-qwen-1019](https://huggingface.co/Musci-research/Musci-ASR-qwen-1019), itself a fine-tune of
[Qwen/Qwen3-ASR-1.7B-hf](https://huggingface.co/Qwen/Qwen3-ASR-1.7B-hf). Training combines full-parameter
supervised fine-tuning (SFT) leveraging the [SURE-Tagger](https://arxiv.org/abs/2610.32198) data selection
framework with **GSPO** reinforcement learning using a composite reward design—combining standard WER-related
rewards with additional reward signals from [READ](https://arxiv.org/abs/2606.04680).

- **Architecture and size.** Qwen3-ASR, 2,038,052,480 parameters (2.04B, as the Open ASR Leaderboard's
  `run_eval.py` counts them). The `1.7B` in the upstream name undercounts.
- **Precision.** bfloat16, one safetensors file of 4.08 GB. This is not a quantization: the model was
  always decoded in bfloat16.
- **Scope.** English, measured. See [Limitations](#limitations) before using it for anything else.

## Open ASR Leaderboard results (HF Jobs `h200`)

Measured on **HF Jobs (`h200`)** using `transformers/submit_jobs_qwen3asr.sh`
([open_asr_leaderboard PR #326](https://github.com/huggingface/open_asr_leaderboard/pull/326), based on
commit `8a49f1c`) and the official `hf-audio/open-asr-leaderboard-transformers` Space on checkpoint
`c89f24c780f2fe01e806a51d820fde766a44f972` (model weights and decoding configuration are unchanged in
subsequent documentation updates). Decoding uses bfloat16, SDPA attention, `max_new_tokens=512`,
`apply_transcription_request(language="en")`, beam search (`num_beams=3` from `generation_config.json`), `batch_size=64` on the 7 short-form datasets
and `batch_size=16` on VoiceCodeBench, scored with the leaderboard's English normalizer.
RTFx depends on the GPU: compare it only with numbers measured on an H200.

| Dataset | WER (%) | RTFx |
| --- | ---: | ---: |
| AMI-Cleaned | 6.43 | 225 |
| Earnings22-Cleaned-AA-chunked | 5.16 | 192 |
| GigaSpeech-Cleaned | 6.65 | 262 |
| SPGISpeech | 1.67 | 318 |
| URGENT2024 | 8.34 | 275 |
| Voice Arena Monsoon en-IN | 3.16 | 224 |
| VoxPopuli-AA-Cleaned | 1.76 | 273 |
| **Average (7 public default splits)** | **4.74** | **290** |
| VoiceCodeBench | 3.29 | 122 |

Averages are plain means of the per-set WERs, as the leaderboard averages them; RTFx is pooled (total audio
over total decoding time).

- **VoiceCodeBench CTEM (pinned `Qwen/Qwen3.8-27B` BF16 judge):** **89.88%** (1332 / 1482 entities; task
  success: 61.33%).
- Raw manifests, CTEM report, and summary are available in our public bucket:
  `hf://buckets/AISpeech/aispeech-asr-eval/AISpeech-aispeech-ASR-1206-hf/`.

Earnings22-Cleaned-AA-chunked ships 341 chunks that merge into 6 calls, and it is scored per call, as the
leaderboard does.

## Usage

Use a Transformers version that includes the native Qwen3-ASR implementation (`5.26.0` was used here).
Neither the `qwen-asr` package nor `trust_remote_code=True` is required.

```python
import torch
from transformers import AutoProcessor, Qwen3ASRForConditionalGeneration

model_id = "AISpeech/aispeech-ASR-1206-hf"
processor = AutoProcessor.from_pretrained(model_id)
model = Qwen3ASRForConditionalGeneration.from_pretrained(
    model_id, dtype=torch.bfloat16, attn_implementation="sdpa"
).to("cuda").eval()

inputs = processor.apply_transcription_request(audio=["sample.wav"], language="en")
inputs = inputs.to(model.device, dtype=model.dtype)
ids = model.generate(**inputs, max_new_tokens=512)
texts = processor.decode(ids[:, inputs["input_ids"].shape[1]:], return_format="transcription_only")
print(texts[0])
```

`language="en"` pins the language instead of letting the model identify it, as the leaderboard's harness
does. `generation_config.json` sets `num_beams=3` by default (pass `num_beams=1` to `model.generate(...)` for
faster greedy decoding). `decode` returns one transcript per input. The processor converts an audio file to
16 kHz mono itself, so a 44.1 kHz stereo WAV works as is.

## Conversion details

The model was trained in the `qwen-asr` package's checkpoint format and converted for this release.

- Converted with the official Transformers `convert_qwen3_asr_to_hf.py` at commit
  `2e12b325d5c4532f3ec5b0ec54e1ff0b7e0db397`, the commit used for
  [Musci-ASR-qwen-1019-hf](https://huggingface.co/Musci-research/Musci-ASR-qwen-1019-hf).
  Environment: Transformers `5.26.0`, PyTorch `2.8.0+cu128`.
- The source checkpoint has `tie_word_embeddings=True` and stores only the shared embedding tensor. Before the
  converter's `strict=True` weight loading, the missing `thinker.lm_head.weight` was restored as an alias of
  `thinker.model.embed_tokens.weight`. No weight was randomly initialized.
- **Lossless.** All 707 tensors of the converted file were compared with the converter's own mapping of
  the source checkpoint: none missing, none extra, every one bit-identical in dtype and value.
- `config.json` is the converter's output without its `auto_map` entry. The converter copies that entry from
  the source checkpoint, and it names a `configuration_qwen3_asr.py` that this repository does not ship, so
  loading with `trust_remote_code=True` failed on it.
- `model.safetensors` sha256: `0f278fd48bb65972097d667c2903f1d47f6edf7237027ec65a6f7ee38ae30801`.

## Training

The model is trained from `Musci-ASR-qwen-1019` in two stages:

- **Stage 1 — Supervised Fine-Tuning (SFT):** Full-parameter fine-tuning on pseudo-labelled English speech
  curated by leveraging the data selection framework **[SURE-Tagger](https://arxiv.org/abs/2610.32198)**
  (*Structured Speech Representations for Compositional Evaluation and Targeted Data Selection*).
- **Stage 2 — Reinforcement Learning (GSPO):** Further optimized with **GSPO** reinforcement learning using
  a composite reward design—combining standard WER-related rewards with additional reward signals from
  **[READ](https://arxiv.org/abs/2606.04680)** (*Read What You Hear: Reference-Free Hypotheses Evaluation with
  Acoustic Discrepancy*). In this stage, the audio encoder is trained with full parameters while the language
  model (LM) is trained with LoRA; the LM LoRA adapter is merged into the released weights.

### Training data

The training splits of LibriSpeech, AMI, Earnings22, GigaSpeech, SPGISpeech, URGENT 2024, Voice Arena Monsoon and
VoxPopuli, plus internal English data curated using [SURE-Tagger](https://arxiv.org/abs/2610.32198). No test
split of any evaluation set was used, and the training data was checked for overlap with them.

## Limitations

- **English only, as measured.** The upstream Qwen3-ASR family supports 52 languages and dialects. This
  fine-tune optimized English and no other language was evaluated, so assume regression there until measured.
- **Long-form audio** is handled by chunking, as in the Earnings22 protocol. No long-form decoding strategy
  is supplied.
- **Benchmark means are not deployment accuracy.** URGENT2024 is noisy speech and Earnings22 rests on 6
  scoring units; neither predicts a particular production domain.
- **Not bit-reproducible.** Decoding of this model changes a small share of hypotheses across batch groupings
  and attention kernels. With `num_beams=3`, about 2.85 % of hypotheses differ between batch sizes 64 and 256
  on our hardware (0.004 WER points on the 7-set public mean), so a per-set difference under about 0.05 WER
  points against the table above is agreement.
- **Timestamps, diarization and streaming** are not provided.

## License and attribution

Apache-2.0, inherited from Qwen3-ASR and Musci-ASR-qwen-1019, both Apache-2.0. Retain the upstream attribution
when redistributing. The conversion used the Transformers converter, Apache-2.0.

`SHA256SUMS` lists every file in this repository.
