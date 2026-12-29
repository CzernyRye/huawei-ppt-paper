#!/usr/bin/env python3
"""Download READ paper PDF and extract/crop all 4 original figures into research/figures/."""

from __future__ import annotations

import shutil
import urllib.request
from pathlib import Path

from PIL import Image
import pymupdf

ROOT = Path(__file__).resolve().parent.parent
RESEARCH_DIR = ROOT / "research"
FIG_DIR = RESEARCH_DIR / "figures"
FIG_DIR.mkdir(parents=True, exist_ok=True)

HEADERS = {"User-Agent": "Mozilla/5.0"}
PDF_URL = "https://arxiv.org/pdf/2606.04680"
PDF_PATH = RESEARCH_DIR / "paper_2606.04680v2.pdf"

# Reusable cached figures from 02-aispeech-asr-insight if needed as fallback
REPO_ROOT = ROOT.parent
CACHE_FIGS = REPO_ROOT / "02-aispeech-asr-insight" / "research" / "figures"


def download(url: str, dest: Path) -> bool:
    try:
        req = urllib.request.Request(url, headers=HEADERS)
        with urllib.request.urlopen(req, timeout=30) as resp:
            data = resp.read()
        if len(data) < 1000:
            print(f"[WARN] Too small ({len(data)} bytes): {url}")
            return False
        dest.write_bytes(data)
        print(f"[OK] Downloaded {dest.name} ({len(data)//1024} KB)")
        return True
    except Exception as exc:
        print(f"[WARN] Failed {url}: {exc}")
        return False


def crop_pdf_region(doc: pymupdf.Document, page_idx: int, rect_pts: tuple[float, float, float, float],
                    out_path: Path, dpi: int = 350) -> tuple[int, int]:
    page = doc[page_idx]
    clip = pymupdf.Rect(*rect_pts)
    zoom = dpi / 72.0
    pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), clip=clip, alpha=False)
    pix.save(str(out_path))
    return pix.width, pix.height


def main() -> None:
    if not PDF_PATH.exists() or PDF_PATH.stat().st_size < 10_000:
        if not download(PDF_URL, PDF_PATH):
            raise SystemExit("Cannot download READ PDF")
    else:
        print(f"[SKIP] {PDF_PATH.name} already cached ({PDF_PATH.stat().st_size//1024} KB)")

    doc = pymupdf.open(str(PDF_PATH))
    print(f"[INFO] Opened {PDF_PATH.name}: {len(doc)} pages")

    # Fig 1: Taxonomy diagram on page 1 (vector drawing above caption at y=292.8)
    w, h = crop_pdf_region(doc, 0, (309.5, 212.5, 543.5, 289.5), FIG_DIR / "fig1_taxonomy.png", dpi=400)
    print(f"[OK] Cropped fig1_taxonomy.png ({w}x{h})")

    # Fig 2: Segment-level combination (HTML PNG, fallback to repo cache or PDF crop)
    f2 = FIG_DIR / "fig2_segment_level.png"
    if not download("https://arxiv.org/html/2606.04680v2/segment_level.png", f2):
        cached = CACHE_FIGS / "fig_read_segment.png"
        if cached.exists():
            shutil.copy2(cached, f2)
            print(f"[OK] Copied cached {cached.name} -> {f2.name}")
        else:
            crop_pdf_region(doc, 2, (55.5, 70.0, 286.0, 141.0), f2, dpi=350)

    # Fig 3: Correlation scatter plot (compare HTML scatter_plot.png vs 350 DPI PDF vector crop)
    f3_html = FIG_DIR / "_fig3_html.png"
    f3_pdf = FIG_DIR / "_fig3_pdf.png"
    got_html = download("https://arxiv.org/html/2606.04680v2/scatter_plot.png", f3_html)
    pw, ph = crop_pdf_region(doc, 2, (310.5, 70.0, 542.5, 151.0), f3_pdf, dpi=400)
    print(f"[INFO] Fig3 PDF crop: {pw}x{ph}")
    f3 = FIG_DIR / "fig3_scatter_corr.png"
    if got_html:
        with Image.open(f3_html) as im:
            hw, hh = im.size
        print(f"[INFO] Fig3 HTML PNG: {hw}x{hh}")
        # Choose sharper higher-resolution image
        if hw >= pw * 0.9:
            shutil.move(str(f3_html), str(f3))
            f3_pdf.unlink(missing_ok=True)
            print(f"[OK] Selected HTML scatter_plot.png ({hw}x{hh})")
        else:
            shutil.move(str(f3_pdf), str(f3))
            f3_html.unlink(missing_ok=True)
            print(f"[OK] Selected PDF vector crop for fig3 ({pw}x{ph})")
    else:
        shutil.move(str(f3_pdf), str(f3))
        print(f"[OK] Selected PDF vector crop for fig3 ({pw}x{ph})")

    # Fig 4: Case study locality (HTML PNG, fallback to repo cache or PDF crop)
    f4 = FIG_DIR / "fig4_case_locality.png"
    if not download("https://arxiv.org/html/2606.04680v2/case.png", f4):
        cached = CACHE_FIGS / "fig_read_case.png"
        if cached.exists():
            shutil.copy2(cached, f4)
            print(f"[OK] Copied cached {cached.name} -> {f4.name}")
        else:
            crop_pdf_region(doc, 3, (55.0, 68.0, 286.0, 165.0), f4, dpi=350)

    print("\n--- READ Figures Summary ---")
    for p in sorted(FIG_DIR.glob("fig*.png")):
        with Image.open(p) as im:
            print(f"  {p.name}: {im.size[0]}x{im.size[1]} ({p.stat().st_size//1024} KB)")


if __name__ == "__main__":
    main()
