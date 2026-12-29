#!/usr/bin/env python3
"""Assemble slide-01.png..slide-12.png into a 3x4 QA contact sheet."""

from __future__ import annotations

from pathlib import Path
from PIL import Image, ImageDraw, ImageFont

PREVIEW_DIR = Path(__file__).resolve().parent.parent / "preview"
OUT_PATH = PREVIEW_DIR / "contact-sheet.png"


def main() -> None:
    slides = sorted(PREVIEW_DIR.glob("slide-[0-9][0-9].png"))
    if not slides:
        raise SystemExit("No slide-XX.png files found in preview/")

    cols, rows = 3, 4
    tw, th = 640, 360
    pad_x, pad_y = 24, 38
    margin = 28

    canvas_w = margin * 2 + cols * tw + (cols - 1) * pad_x
    canvas_h = margin * 2 + rows * th + (rows - 1) * pad_y + 32
    sheet = Image.new("RGB", (canvas_w, canvas_h), (244, 245, 247))
    draw = ImageDraw.Draw(sheet)

    try:
        font = ImageFont.truetype("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", 16)
        title_font = ImageFont.truetype("/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc", 20)
    except Exception:
        font = ImageFont.load_default()
        title_font = font

    draw.text((margin, 14), "SURE-Tagger 论文深度洞察 PPT — 12 页总览质检（Contact Sheet）", fill=(17, 17, 17), font=title_font)

    for idx, sp in enumerate(slides[:cols * rows]):
        r = idx // cols
        c = idx % cols
        x = margin + c * (tw + pad_x)
        y = margin + 32 + r * (th + pad_y)
        with Image.open(sp) as im:
            thumb = im.convert("RGB").resize((tw, th), Image.Resampling.LANCZOS)
        # Subtle shadow border
        draw.rectangle((x - 1, y - 1, x + tw, y + th), outline=(195, 195, 195), width=1)
        sheet.paste(thumb, (x, y))
        draw.text((x, y + th + 6), f"Slide {idx + 1:02d}  ({sp.name})", fill=(80, 80, 80), font=font)

    sheet.save(OUT_PATH, optimize=True)
    print(f"Saved contact sheet: {OUT_PATH} ({sheet.width}x{sheet.height}, {len(slides)} slides)")


if __name__ == "__main__":
    main()
