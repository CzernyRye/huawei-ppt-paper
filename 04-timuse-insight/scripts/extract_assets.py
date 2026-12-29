#!/usr/bin/env python3
"""Download TIMUSE paper PDF and extract/crop both original figures into research/figures/."""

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
PDF_URL = "https://arxiv.org/pdf/2610.34814"
PDF_PATH = RESEARCH_DIR / "paper_2610.34814v1.pdf"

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
                    out_path: Path, dpi: int = 400) -> tuple[int, int]:
    page = doc[page_idx]
    clip = pymupdf.Rect(*rect_pts)
    zoom = dpi / 72.0
    pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), clip=clip, alpha=False)
    pix.save(str(out_path))
    return pix.width, pix.height


def main() -> None:
    if not PDF_PATH.exists() or PDF_PATH.stat().st_size < 10_000:
        if not download(PDF_URL, PDF_PATH):
            raise SystemExit("Cannot download TIMUSE PDF")
    else:
        print(f"[SKIP] {PDF_PATH.name} already cached ({PDF_PATH.stat().st_size//1024} KB)")

    doc = pymupdf.open(str(PDF_PATH))
    print(f"[INFO] Opened {PDF_PATH.name}: {len(doc)} pages")

    # Fig 1: Overview diagram from HTML (2423x1398), fallback to repo cache
    f1 = FIG_DIR / "fig1_timuse_overview.png"
    if not download("https://arxiv.org/html/2610.34814v1/figures/main.drawio.png", f1):
        cached = CACHE_FIGS / "fig_timuse_main.png"
        if cached.exists():
            shutil.copy2(cached, f1)
            print(f"[OK] Copied cached {cached.name} -> {f1.name}")
        else:
            raise SystemExit("Cannot get TIMUSE Fig 1")

    # Fig 2: CER gains of text initialization across degradations & severities (vector on PDF p.4)
    # Measured coordinates: y from 195..348, x from 311..561
    w, h = crop_pdf_region(doc, 3, (311.0, 194.5, 561.5, 347.5), FIG_DIR / "fig2_cer_gains_severity.png", dpi=400)
    print(f"[OK] Cropped fig2_cer_gains_severity.png ({w}x{h})")

    print("\n--- TIMUSE Figures Summary ---")
    for p in sorted(FIG_DIR.glob("fig*.png")):
        with Image.open(p) as im:
            print(f"  {p.name}: {im.size[0]}x{im.size[1]} ({p.stat().st_size//1024} KB)")


if __name__ == "__main__":
    main()
