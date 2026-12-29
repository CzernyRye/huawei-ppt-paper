#!/usr/bin/env python3
"""Download SURE-Tagger (arXiv:2610.32198v2) PDF and original figures, and crop Fig 4."""

from __future__ import annotations

import os
import urllib.request
from pathlib import Path

import fitz  # PyMuPDF
from PIL import Image, ImageChops

BASE_DIR = Path(__file__).resolve().parent.parent
RESEARCH_DIR = BASE_DIR / "research"
FIG_DIR = RESEARCH_DIR / "figures"
FIG_DIR.mkdir(parents=True, exist_ok=True)

HEADERS = {"User-Agent": "Mozilla/5.0 (compatible; ResearchAssetFetcher/1.0)"}

PDF_URL = "https://arxiv.org/pdf/2610.32198"
PDF_PATH = RESEARCH_DIR / "paper_2610.32198v2.pdf"

HTML_FIGS = {
    "fig1_motivation.png": "https://arxiv.org/html/2610.32198v2/motivation.png",
    "fig2_schema_state.png": "https://arxiv.org/html/2610.32198v2/schema_state.png",
    "fig3_tag_bench.png": "https://arxiv.org/html/2610.32198v2/Tag_Bench_Editable.png",
    "fig5_mds_space.png": "https://arxiv.org/html/2610.32198v2/mds_space.png",
    "fig6_hotwer.png": "https://arxiv.org/html/2610.32198v2/hotwer.png",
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


def trim_whitespace(img: Image.Image, pad: int = 18, thresh: int = 248) -> Image.Image:
    rgb = img.convert("RGB")
    bg = Image.new("RGB", rgb.size, (255, 255, 255))
    diff = ImageChops.difference(rgb, bg)
    gray = diff.convert("L")
    mask = gray.point(lambda x: 255 if x > (255 - thresh) else 0)
    bbox = mask.getbbox()
    if not bbox:
        return rgb
    left = max(0, bbox[0] - pad)
    top = max(0, bbox[1] - pad)
    right = min(rgb.width, bbox[2] + pad)
    bottom = min(rgb.height, bbox[3] + pad)
    return rgb.crop((left, top, right, bottom))


def extract_fig4_from_pdf(pdf_path: Path, out_path: Path) -> None:
    doc = fitz.open(pdf_path)
    # Page 6 (0-indexed 5) contains Figure 4: Real vs Synthetic Data - RPS Radar Comparison
    page = doc[5]
    # Find text blocks to locate top (below "Under review") and bottom (above "Figure 4:")
    blocks = page.get_text("blocks")
    page_rect = page.rect
    top_y = page_rect.height * 0.08
    bottom_y = page_rect.height * 0.50

    for b in blocks:
        x0, y0, x1, y1, text, *_ = b
        t = text.strip()
        if "Under review" in t and y0 < page_rect.height * 0.12:
            top_y = max(top_y, y1 + 4)
        if t.startswith("Figure 4:"):
            bottom_y = min(bottom_y, y0 - 4)
        if t.startswith("Table 1:"):
            bottom_y = min(bottom_y, y0 - 16)

    clip = fitz.Rect(page_rect.width * 0.07, top_y, page_rect.width * 0.93, bottom_y)
    pix = page.get_pixmap(dpi=300, clip=clip, alpha=False)
    img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
    trimmed = trim_whitespace(img, pad=18, thresh=246)
    trimmed.save(out_path, optimize=True)
    print(f"Extracted {out_path.name}: {trimmed.width}x{trimmed.height} (clip y={top_y:.1f}..{bottom_y:.1f})")
    doc.close()


def main() -> None:
    # 1. PDF
    if not PDF_PATH.exists() or PDF_PATH.stat().st_size < 100_000:
        download(PDF_URL, PDF_PATH)
    else:
        print(f"PDF already present: {PDF_PATH.name} ({PDF_PATH.stat().st_size:,} bytes)")

    # 2. HTML figures
    for fname, url in HTML_FIGS.items():
        dest = FIG_DIR / fname
        download(url, dest)
        with Image.open(dest) as im:
            print(f"  -> {fname}: {im.width}x{im.height} mode={im.mode}")

    # 3. Extract Figure 4 from PDF page 6
    extract_fig4_from_pdf(PDF_PATH, FIG_DIR / "fig4_rps_radar.png")


if __name__ == "__main__":
    main()
