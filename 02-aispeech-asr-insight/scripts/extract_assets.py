#!/usr/bin/env python3
"""Download primary model cards, specs, and original paper figures for AISpeech ASR insight PPT."""

from __future__ import annotations

import shutil
import urllib.request
from pathlib import Path

from PIL import Image

REPO_ROOT = Path(__file__).resolve().parent.parent.parent
OUT_DIR = Path(__file__).resolve().parent.parent
RESEARCH_DIR = OUT_DIR / "research"
FIG_DIR = RESEARCH_DIR / "figures"
RESEARCH_DIR.mkdir(parents=True, exist_ok=True)
FIG_DIR.mkdir(parents=True, exist_ok=True)

HEADERS = {"User-Agent": "Mozilla/5.0 (compatible; ResearchAssetFetcher/1.0)"}

DOCS = {
    "modelcard_1212.md": "https://huggingface.co/AISpeech/aispeech-ASR-pro-1212-hf/raw/main/README.md",
    "system_1212.json": "https://huggingface.co/AISpeech/aispeech-ASR-pro-1212-hf/raw/main/system.json",
    "technical_report_1212.md": "https://huggingface.co/AISpeech/aispeech-ASR-pro-1212-hf/raw/main/docs/TECHNICAL_REPORT.md",
    "modelcard_1206.md": "https://huggingface.co/AISpeech/aispeech-ASR-1206-hf/raw/main/README.md",
}

FIGURES = {
    "fig_read_segment.png": "https://arxiv.org/html/2606.04680v2/segment_level.png",
    "fig_read_case.png": "https://arxiv.org/html/2606.04680v2/case.png",
    "fig_timuse_main.png": "https://arxiv.org/html/2610.34814v1/figures/main.drawio.png",
}


def download(url: str, dest: Path) -> None:
    req = urllib.request.Request(url, headers=HEADERS)
    with urllib.request.urlopen(req, timeout=60) as resp:
        status = getattr(resp, "status", 200)
        if status != 200:
            raise RuntimeError(f"HTTP {status} for {url}")
        data = resp.read()
    dest.write_bytes(data)
    print(f"Downloaded {dest.name}: {len(data):,} bytes")


def main() -> None:
    for fname, url in DOCS.items():
        download(url, RESEARCH_DIR / fname)

    # Copy SURE-Tagger overview figure from 01-sure-tagger-insight
    sure_src = REPO_ROOT / "01-sure-tagger-insight" / "research" / "figures" / "fig2_schema_state.png"
    sure_dst = FIG_DIR / "fig_sure_overview.png"
    shutil.copy2(sure_src, sure_dst)
    with Image.open(sure_dst) as im:
        print(f"Copied {sure_dst.name}: {im.width}x{im.height} mode={im.mode}")

    # Download READ & TIMUSE original figures
    for fname, url in FIGURES.items():
        dest = FIG_DIR / fname
        download(url, dest)
        with Image.open(dest) as im:
            print(f"  -> {fname}: {im.width}x{im.height} mode={im.mode}")


if __name__ == "__main__":
    main()
