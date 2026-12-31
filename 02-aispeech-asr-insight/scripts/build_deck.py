#!/usr/bin/env python3
"""Build a 12-slide plain-Chinese, ZERO-abbreviation Huawei-style PPTX for AISpeech ASR Insight Report.

Key principles:
  - Plain, approachable explanations (no jargon or cryptic acronyms anywhere in body/tables/charts)
  - Unmistakable top '一眼看懂｜' summary banner AND bottom '本页总结｜' takeaway bar on EVERY content slide
  - Cover slide includes a dedicated '这份报告讲什么（一眼看懂）' box
  - Strictly ZERO speaker notes (notes_chars == 0)
"""

from __future__ import annotations

from pathlib import Path
from typing import Optional, Sequence, Tuple

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

# ---------------------------------------------------------------------------
# Paths
# ---------------------------------------------------------------------------
BASE_DIR = Path(__file__).resolve().parent.parent
FIG_DIR = BASE_DIR / "research" / "figures"
OUT_PPTX = BASE_DIR / "AISpeech_思必驰ASR深度洞察报告.pptx"

# ---------------------------------------------------------------------------
# Huawei Editorial Palette (汇报版)
# ---------------------------------------------------------------------------
C_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
C_BLACK = RGBColor(0x11, 0x11, 0x11)
C_TEXT = RGBColor(0x26, 0x26, 0x26)
C_SUB = RGBColor(0x59, 0x59, 0x59)
C_MUTED = RGBColor(0x8C, 0x8C, 0x8C)
C_BORDER = RGBColor(0xD9, 0xD9, 0xD9)
C_BORDER_STRONG = RGBColor(0xBF, 0xBF, 0xBF)
C_BG_GRAY = RGBColor(0xF5, 0xF6, 0xF8)
C_BG_LIGHT = RGBColor(0xFA, 0xFB, 0xFC)

C_RED = RGBColor(0xC7, 0x00, 0x0B)
C_RED_DARK = RGBColor(0x9E, 0x00, 0x09)
C_RED_PALE = RGBColor(0xFD, 0xEB, 0xEC)
C_RED_MID = RGBColor(0xF6, 0xC8, 0xCA)

C_NAVY = RGBColor(0x1F, 0x3A, 0x5F)
C_NAVY_PALE = RGBColor(0xEE, 0xF3, 0xF8)
C_NAVY_BORDER = RGBColor(0xC3, 0xD0, 0xDE)

C_GREEN_BG = RGBColor(0xEA, 0xF3, 0xEC)
C_GREEN_TXT = RGBColor(0x1B, 0x5E, 0x20)
C_AMBER_BG = RGBColor(0xFE, 0xF6, 0xE7)
C_AMBER_TXT = RGBColor(0x8A, 0x53, 0x00)
C_AMBER_BORDER = RGBColor(0xF1, 0xD5, 0xA0)

FONT_CN = "Noto Sans CJK SC"

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)
MARGIN_X = 0.48
CONTENT_W = 13.333 - 2 * MARGIN_X  # 12.373 in
TOTAL_SLIDES = 16
FOOTER_DEFAULT = "数据来源：思必驰官方模型说明与技术报告、三篇公开论文（SURE-Tagger / READ / TIMUSE）及公开英语语音识别排行榜（2026 年 12 月）"


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def set_east_asian_font(run, font_name: str = FONT_CN) -> None:
    run.font.name = font_name
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            rPr.append(el)
        el.set("typeface", font_name)


def remove_shadow(shape) -> None:
    shape.shadow.inherit = False
    el = shape._element
    p_style = el.find(qn("p:style"))
    if p_style is not None:
        eff_ref = p_style.find(qn("a:effectRef"))
        if eff_ref is not None:
            eff_ref.set("idx", "0")
    spPr = el.find(qn("p:spPr"))
    if spPr is not None:
        for old in spPr.findall(qn("a:effectLst")):
            spPr.remove(old)
        spPr.append(OxmlElement("a:effectLst"))


def set_cell_border(cell, color_hex: str = "D9D9D9", width_pt: float = 0.55,
                    sides: Tuple[str, ...] = ("lnL", "lnR", "lnT", "lnB")) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    w = str(int(width_pt * 12700))
    for side in ("lnL", "lnR", "lnT", "lnB"):
        old = tcPr.find(qn(f"a:{side}"))
        if old is not None:
            tcPr.remove(old)
        ln = OxmlElement(f"a:{side}")
        ln.set("w", w)
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        ln.set("algn", "ctr")
        if side in sides:
            solid = OxmlElement("a:solidFill")
            srgb = OxmlElement("a:srgbClr")
            srgb.set("val", color_hex)
            solid.append(srgb)
            ln.append(solid)
        else:
            ln.append(OxmlElement("a:noFill"))
        tcPr.append(ln)


def set_cell_margins(cell, l: float = 0.055, r: float = 0.055, t: float = 0.028, b: float = 0.028) -> None:
    cell.margin_left = Inches(l)
    cell.margin_right = Inches(r)
    cell.margin_top = Inches(t)
    cell.margin_bottom = Inches(b)


def add_rect(slide, x: float, y: float, w: float, h: float,
             fill: Optional[RGBColor] = C_WHITE,
             border: Optional[RGBColor] = C_BORDER,
             border_pt: float = 0.75,
             rounded: bool = False):
    stype = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(stype, Inches(x), Inches(y), Inches(w), Inches(h))
    if rounded:
        try:
            sh.adjustments[0] = 0.07
        except Exception:
            pass
    if fill is None:
        sh.fill.background()
    else:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill
    if border is None:
        sh.line.fill.background()
    else:
        sh.line.color.rgb = border
        sh.line.width = Pt(border_pt)
    remove_shadow(sh)
    return sh


def add_textbox(slide, x: float, y: float, w: float, h: float,
                text: str = "", font_size: float = 9.5,
                bold: bool = False, color: RGBColor = C_TEXT,
                align: PP_ALIGN = PP_ALIGN.LEFT,
                valign: MSO_ANCHOR = MSO_ANCHOR.TOP,
                line_spacing: float = 1.20,
                font_name: str = FONT_CN,
                margin: Tuple[float, float, float, float] = (0.02, 0.02, 0.01, 0.01)):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(margin[0])
    tf.margin_right = Inches(margin[1])
    tf.margin_top = Inches(margin[2])
    tf.margin_bottom = Inches(margin[3])
    if text:
        p = tf.paragraphs[0]
        p.alignment = align
        p.line_spacing = line_spacing
        r = p.add_run()
        r.text = text
        r.font.size = Pt(font_size)
        r.font.bold = bold
        r.font.color.rgb = color
        set_east_asian_font(r, font_name)
    return tb


def add_rich_para(tf, segments: Sequence[Tuple[str, float, bool, RGBColor]],
                  first: bool = False,
                  align: PP_ALIGN = PP_ALIGN.LEFT,
                  line_spacing: float = 1.22,
                  space_before: float = 0.0,
                  space_after: float = 2.0,
                  font_name: str = FONT_CN):
    p = tf.paragraphs[0] if first else tf.add_paragraph()
    p.alignment = align
    p.line_spacing = line_spacing
    p.space_before = Pt(space_before)
    p.space_after = Pt(space_after)
    for text, size, bold, color in segments:
        r = p.add_run()
        r.text = text
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.color.rgb = color
        set_east_asian_font(r, font_name)
    return p


def add_image_fit(slide, img_path: Path, x: float, y: float, w: float, h: float,
                  pad: float = 0.05,
                  frame_border: Optional[RGBColor] = C_BORDER,
                  frame_fill: Optional[RGBColor] = C_WHITE,
                  caption: Optional[str] = None,
                  caption_h: float = 0.24,
                  caption_size: float = 7.2):
    box_h = h - (caption_h if caption else 0.0)
    if frame_border is not None or frame_fill is not None:
        add_rect(slide, x, y, w, box_h, fill=frame_fill, border=frame_border, border_pt=0.75)

    with Image.open(img_path) as im:
        iw, ih = im.size
    avail_w = w - 2 * pad
    avail_h = box_h - 2 * pad
    scale = min(avail_w / iw, avail_h / ih)
    dw = iw * scale
    dh = ih * scale
    dx = x + (w - dw) / 2
    dy = y + (box_h - dh) / 2
    pic = slide.shapes.add_picture(str(img_path), Inches(dx), Inches(dy), Inches(dw), Inches(dh))

    if caption:
        add_textbox(
            slide, x, y + box_h + 0.02, w, caption_h - 0.02,
            text=caption, font_size=caption_size, color=C_MUTED,
            align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP, line_spacing=1.08,
            margin=(0.01, 0.01, 0.0, 0.0)
        )
    return pic


def add_chapter_nav(slide, active_idx: int) -> None:
    labels = ["全貌与成绩", "难题与破局", "自研怎么学"]
    seg_w, seg_h = 0.98, 0.30
    start_x = 13.333 - MARGIN_X - seg_w * 3
    y = 0.22
    for i, lab in enumerate(labels):
        active = (i == active_idx)
        sh = add_rect(
            slide, start_x + i * seg_w, y, seg_w, seg_h,
            fill=C_RED if active else C_BG_GRAY,
            border=C_RED if active else C_BORDER_STRONG,
            border_pt=0.75,
        )
        tf = sh.text_frame
        tf.word_wrap = False
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(0)
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = lab
        r.font.size = Pt(8.5)
        r.font.bold = active
        r.font.color.rgb = C_WHITE if active else C_SUB
        set_east_asian_font(r)


def add_slide_chrome(slide, title: str, tldr: str, page_num: int,
                     takeaway: str,
                     chapter_idx: Optional[int] = None,
                     footer_source: str = FOOTER_DEFAULT) -> None:
    """Two-anchor summary chrome: top navy '一眼看懂｜' banner + bottom red '本页总结｜' bar."""
    bg = slide.background
    bg.fill.solid()
    bg.fill.fore_color.rgb = C_WHITE

    add_rect(slide, 0, 0, 13.333, 0.045, fill=C_RED, border=None)

    title_w = CONTENT_W - (3.08 if chapter_idx is not None else 0.0)
    add_textbox(
        slide, MARGIN_X, 0.17, title_w, 0.42,
        text=title, font_size=14.4, bold=True, color=C_BLACK,
        align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.05,
        margin=(0.0, 0.02, 0.0, 0.0)
    )
    if chapter_idx is not None:
        add_chapter_nav(slide, chapter_idx)

    # Top "一眼看懂" instant summary banner
    sy, sh = 0.65, 0.42
    add_rect(slide, MARGIN_X, sy, CONTENT_W, sh, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.75)
    add_rect(slide, MARGIN_X, sy, 0.065, sh, fill=C_NAVY, border=None)
    tb_top = add_textbox(slide, MARGIN_X + 0.16, sy, CONTENT_W - 0.26, sh,
                         valign=MSO_ANCHOR.MIDDLE, margin=(0, 0.02, 0, 0))
    add_rich_para(
        tb_top.text_frame,
        [("一眼看懂｜", 9.6, True, C_NAVY), (tldr, 9.5, False, C_BLACK)],
        first=True, line_spacing=1.10, space_after=0
    )

    # Bottom "本页总结" takeaway bar
    vy, vh = 6.60, 0.48
    add_rect(slide, MARGIN_X, vy, CONTENT_W, vh, fill=C_RED_PALE, border=C_RED_MID, border_pt=0.75)
    add_rect(slide, MARGIN_X, vy, 0.065, vh, fill=C_RED, border=None)
    tb_bot = add_textbox(slide, MARGIN_X + 0.17, vy, CONTENT_W - 0.26, vh,
                         valign=MSO_ANCHOR.MIDDLE, margin=(0, 0.02, 0, 0))
    add_rich_para(
        tb_bot.text_frame,
        [("本页总结｜", 9.6, True, C_RED), (takeaway, 9.3, False, C_BLACK)],
        first=True, line_spacing=1.12, space_after=0
    )

    add_textbox(slide, MARGIN_X, 7.15, CONTENT_W - 1.0, 0.24,
                text=footer_source, font_size=7.0, color=C_MUTED,
                valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_textbox(slide, 13.333 - MARGIN_X - 0.9, 7.15, 0.9, 0.24,
                text=f"{page_num} / {TOTAL_SLIDES}", font_size=7.8, color=C_MUTED,
                align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))


def add_badge(slide, x: float, y: float, text: str, size: float = 0.26,
              bg: RGBColor = C_RED, font_size: float = 8.8):
    sh = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(size), Inches(size))
    sh.fill.solid()
    sh.fill.fore_color.rgb = bg
    sh.line.fill.background()
    remove_shadow(sh)
    tf = sh.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(0)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = text
    r.font.size = Pt(font_size)
    r.font.bold = True
    r.font.color.rgb = C_WHITE
    set_east_asian_font(r)
    return sh


def add_arrow_right(slide, x: float, y: float, w: float = 0.20, h: float = 0.14, color: RGBColor = C_RED):
    sh = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid()
    sh.fill.fore_color.rgb = color
    sh.line.fill.background()
    remove_shadow(sh)
    return sh


def add_pill(slide, x: float, y: float, w: float, h: float, text: str,
             fg: RGBColor = C_RED, bg: RGBColor = C_RED_PALE,
             border: RGBColor = C_RED_MID, font_size: float = 7.4):
    sh = add_rect(slide, x, y, w, h, fill=bg, border=border, border_pt=0.65, rounded=True)
    tf = sh.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(0)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = text
    r.font.size = Pt(font_size)
    r.font.bold = True
    r.font.color.rgb = fg
    set_east_asian_font(r)
    return sh


def style_table_cell(cell, text: str, size: float = 8.0, bold: bool = False,
                     color: RGBColor = C_TEXT, bg: Optional[RGBColor] = None,
                     align: PP_ALIGN = PP_ALIGN.CENTER, font_name: str = FONT_CN,
                     border_hex: str = "D9D9D9", pad_lr: float = 0.05, pad_tb: float = 0.025) -> None:
    if bg is not None:
        cell.fill.solid()
        cell.fill.fore_color.rgb = bg
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    set_cell_margins(cell, l=pad_lr, r=pad_lr, t=pad_tb, b=pad_tb)
    set_cell_border(cell, color_hex=border_hex, width_pt=0.55)
    tf = cell.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    p.line_spacing = 1.12
    r = p.add_run()
    r.text = text
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.color.rgb = color
    set_east_asian_font(r, font_name)


# ---------------------------------------------------------------------------
# Slide Builders (1–12, Plain Chinese, Zero Abbreviations, NO Speaker Notes)
# ---------------------------------------------------------------------------
def build_slide_01_cover(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = C_WHITE

    add_rect(slide, 0, 0, 13.333, 0.08, fill=C_RED, border=None)

    add_textbox(slide, 0.72, 0.92, 6.4, 0.30,
                text="语音识别前沿技术洞察 · 大白话精简版（2026 年 12 月）",
                font_size=10.5, bold=True, color=C_RED, margin=(0, 0, 0, 0))

    tb = add_textbox(slide, 0.72, 1.32, 6.45, 1.68, margin=(0, 0, 0, 0))
    add_rich_para(tb.text_frame, [("思必驰语音识别系统", 31.5, True, C_BLACK)],
                  first=True, line_spacing=1.14, space_after=6)
    add_rich_para(tb.text_frame, [("深度洞察报告\n通俗讲透榜单第一的秘密与自研怎么学", 19.5, True, C_BLACK)],
                  line_spacing=1.32, space_after=0)

    add_rect(slide, 0.72, 3.06, 1.70, 0.055, fill=C_RED, border=None)

    # Dedicated plain-language summary card right on the cover
    add_rect(slide, 0.72, 3.30, 6.32, 1.48, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.85)
    add_rect(slide, 0.72, 3.30, 0.075, 1.48, fill=C_NAVY, border=None)
    add_textbox(slide, 0.94, 3.40, 5.8, 0.24, text="这份报告讲什么（一眼看懂）",
                font_size=9.6, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    add_textbox(slide, 0.94, 3.68, 5.90, 0.98,
                text="思必驰基于 Qwen3-ASR 打造出轻量单模型，并联合多款开源模型组成旗舰集成系统，在国际公开英语语音识别排行榜拿下开放权重第一、盲测总第一。本报告用通俗大白话讲透三件事（专有名词保留英文）：① 它是什么模型、能干啥不能干啥；② 靠哪三篇论文（SURE-Tagger / READ / TIMUSE）解决哪些真难题；③ 我们自研语音识别怎么学、怎么避坑。",
                font_size=9.0, color=C_TEXT, line_spacing=1.32, margin=(0, 0, 0, 0))

    cards = [
        ("Qwen3-ASR · 双版本", "20.4 亿 / 203.9 亿 · 仅英语"),
        ("开源第一 · 盲测总第一", "九集平均 4.70% · 盲测 6.89%"),
        ("三篇论文接力破局", "SURE-Tagger · READ · TIMUSE"),
    ]
    cw, gap = 2.02, 0.13
    for i, (k, v) in enumerate(cards):
        cx = 0.72 + i * (cw + gap)
        add_rect(slide, cx, 5.04, cw, 0.86, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.75)
        add_rect(slide, cx, 5.04, cw, 0.05, fill=C_RED if i == 1 else C_NAVY, border=None)
        add_textbox(slide, cx + 0.10, 5.20, cw - 0.20, 0.30, text=k, font_size=10.4, bold=True,
                    color=C_RED_DARK if i == 1 else C_NAVY, margin=(0, 0, 0, 0))
        add_textbox(slide, cx + 0.10, 5.54, cw - 0.20, 0.24, text=v, font_size=7.3, color=C_SUB, margin=(0, 0, 0, 0))

    add_image_fit(slide, FIG_DIR / "gen_cover_aispeech.png", 7.35, 1.15, 5.45, 4.75,
                  pad=0.06, frame_border=C_BORDER, frame_fill=C_WHITE)

    add_rect(slide, 0.72, 6.72, 11.89, 0.015, fill=C_BORDER, border=None)
    add_textbox(slide, 0.72, 6.84, 9.6, 0.28,
                text="汇报版 · 原生可编辑幻灯片 · 共 16 页 · 无演讲稿（通俗中文讲解 + 专有名词保留英文 + 三大技术深度拆解）",
                font_size=8.0, color=C_MUTED, margin=(0, 0, 0, 0))
    add_textbox(slide, 11.0, 6.84, 1.61, 0.28, text="2026 年 12 月",
                font_size=8.0, color=C_MUTED, align=PP_ALIGN.RIGHT, margin=(0, 0, 0, 0))


def build_slide_02_overview(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="全篇导读：三步看懂思必驰如何拿下全球开源第一",
        tldr="只讲三件事：它长啥样排第几、三大核心技术到底怎么配合落地的、我们自己做语音识别怎么学。",
        page_num=2,
        takeaway="思必驰赢的不是“无脑堆参数”，而是把“精准挑数据、反向听音练奖励、多降噪分级协作”串成了严密闭环。",
    )

    # Top big plain-English story box
    add_rect(slide, MARGIN_X, 1.24, CONTENT_W, 1.10, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.8)
    add_rect(slide, MARGIN_X, 1.24, 0.075, 1.10, fill=C_RED, border=None)
    add_textbox(slide, MARGIN_X + 0.22, 1.34, 2.5, 0.24, text="用一句话讲完它的成功秘诀",
                font_size=9.5, bold=True, color=C_RED_DARK, margin=(0, 0, 0, 0))
    tb = add_textbox(slide, MARGIN_X + 0.22, 1.62, CONTENT_W - 0.44, 0.62, margin=(0, 0, 0, 0))
    add_rich_para(tb.text_frame, [
        ("它先基于开源 ", 11.0, False, C_TEXT),
        ("Qwen3-ASR", 11.0, True, C_NAVY),
        (" 底座，用", 11.0, False, C_TEXT),
        ("数据贴标签法（SURE-Tagger）", 11.0, True, C_NAVY),
        ("精准挑出补短板的录音，再借", 11.0, False, C_TEXT),
        ("反向听音校验法（READ）", 11.0, True, C_RED),
        ("练出一个又小又准的 20.4 亿参数单模型；最后配上一套", 11.0, False, C_TEXT),
        ("“三级会诊”系统", 11.0, True, C_NAVY),
        ("，遇到特别吵的录音才叫上", 11.0, False, C_TEXT),
        ("两步语音修复法（TIMUSE）", 11.0, True, C_RED),
        ("帮忙验音，从而拿下开源与盲测双料第一。", 11.0, False, C_TEXT),
    ], first=True, line_spacing=1.30, space_after=0)

    chapters = [
        ("01", "全貌与成绩", "第 3–5 页", C_NAVY, [
            "说清两个版本的基础参数与硬件要求",
            "明确回答：它只测过英语，不是多语种",
            "用“医院三级会诊”讲明白系统架构",
            "展示排行榜成绩并核对总分计算公式",
        ]),
        ("02", "难题与破局", "第 6–14 页", C_RED, [
            "SURE-Tagger（2 页）：4 类专家 + 校验 + 挑难样本",
            "READ（2 页）：原论文多候选 → 训练奖励 + 双向融合",
            "TIMUSE（3 页）：训练/推理降噪、3 模型测噪路由与协作",
            "五步拆账表：强噪声直降 13.2% 与 4 项工程亮点",
        ]),
        ("03", "自研怎么学", "第 15–16 页", C_NAVY, [
            "提炼五条我们现在就能直接照抄的好打法",
            "划出四个千万别照搬的红线与部署大坑",
            "用“花销—收益”四象限图排好先后顺序",
            "给出未来半年分三阶段落地的具体清单",
        ]),
    ]
    cw, gap = (CONTENT_W - 0.36) / 3, 0.18
    for i, (num, cname, pages, acc, items) in enumerate(chapters):
        cx = MARGIN_X + i * (cw + gap)
        add_rect(slide, cx, 2.58, cw, 2.38, fill=C_WHITE, border=C_BORDER, border_pt=0.8)
        add_rect(slide, cx, 2.58, cw, 0.06, fill=acc, border=None)
        add_textbox(slide, cx + 0.18, 2.78, 0.56, 0.38, text=num, font_size=20.0, bold=True, color=acc, margin=(0, 0, 0, 0))
        add_textbox(slide, cx + 0.72, 2.82, 2.1, 0.32, text=cname, font_size=13.5, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_pill(slide, cx + cw - 0.98, 2.84, 0.82, 0.26, pages, fg=acc,
                 bg=C_RED_PALE if acc == C_RED else C_NAVY_PALE,
                 border=C_RED_MID if acc == C_RED else C_NAVY_BORDER, font_size=7.4)
        add_rect(slide, cx + 0.18, 3.28, cw - 0.36, 0.012, fill=C_BORDER, border=None)
        tb = add_textbox(slide, cx + 0.18, 3.44, cw - 0.36, 1.38, margin=(0, 0, 0, 0))
        for j, it in enumerate(items):
            add_rich_para(tb.text_frame, [("▪  ", 9.0, True, acc), (it, 9.0, False, C_TEXT)],
                          first=(j == 0), line_spacing=1.26, space_after=6)

    kpis = [
        ("4.70%", "九个测试集平均词错率", "62 个开放权重对手里排第 1", C_RED),
        ("6.89%", "盲测集平均词错率", "击败全部 89 个对手排总第 1", C_NAVY),
        ("290 倍速度", "轻量版 1 秒处理 290 秒", "4.08 GB 权重 · 可直接免费商用", C_RED),
        ("少错 13.2%", "五步叠加降强噪声错率", "词错率从 7.19% 压到 6.24%", C_NAVY),
    ]
    kw = (CONTENT_W - 0.45) / 4
    for i, (val, lab, sub, col) in enumerate(kpis):
        kx = MARGIN_X + i * (kw + 0.15)
        add_rect(slide, kx, 5.24, kw, 1.12, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.75)
        add_textbox(slide, kx + 0.14, 5.36, kw - 0.28, 0.36, text=val, font_size=15.6, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, kx + 0.14, 5.77, kw - 0.28, 0.24, text=lab, font_size=8.6, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, kx + 0.14, 6.03, kw - 0.28, 0.24, text=sub, font_size=7.6, color=C_SUB, margin=(0, 0, 0, 0))


def build_slide_03_basics_language(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="基础定位：只测过英语的离线识别系统，暂不支持中文和实时字幕",
        tldr="官方发布的两个版本都是“英语单语种离线版”——方法以后能搬到中文，但现成权重别直接拿去识别中文。",
        page_num=3,
        chapter_idx=0,
        takeaway="对外选型记住一句话：想轻量可商用选“单模型轻量版”，想刷极限精度且只做离线英语测试才看“旗舰集成版”。",
    )

    # Clear single-language vs multi-language verdict box
    add_rect(slide, MARGIN_X, 1.24, CONTENT_W, 0.98, fill=C_RED_PALE, border=C_RED_MID, border_pt=0.9)
    add_rect(slide, MARGIN_X, 1.24, 0.08, 0.98, fill=C_RED, border=None)
    add_pill(slide, MARGIN_X + 0.20, 1.44, 1.88, 0.32, "单语种还是多语种？", fg=C_WHITE, bg=C_RED, border=C_RED, font_size=8.0)
    tb = add_textbox(slide, MARGIN_X + 2.24, 1.32, CONTENT_W - 2.44, 0.82, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_rich_para(tb.text_frame, [
        ("明确答案：已发布权重只针对英语（严格英语单语种）", 10.8, True, C_RED_DARK),
    ], first=True, line_spacing=1.18, space_after=4)
    add_rich_para(tb.text_frame, [
        ("虽然它的单模型轻量版是基于开源 Qwen3-ASR（Qwen3-ASR-1.7B，原生支持 52 种语言和方言）演进而来，但思必驰只用英语数据做了深度微调和评测，并明确提醒“其他语言效果默认会变差”。好消息是：背后的三篇论文方法本身都在中文、中英夹杂和多语种上证明有效，我们自研完全可以照搬思路。", 8.4, False, C_TEXT),
    ], line_spacing=1.24, space_after=0)

    # Dual-track plain-Chinese specs table
    add_textbox(slide, MARGIN_X, 2.38, 8.0, 0.24, text="两个开源版本的通俗规格对比表",
                font_size=9.4, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))

    headers = ["对比项", "单模型轻量版（aispeech-ASR-1206）", "旗舰集成版（aispeech-ASR-pro-1212）"]
    rows = [
        ["排行榜成绩", "全部 9 集平均 5.30% · 单模型第 2 名", "全部 9 集平均 4.70% · 开源第 1、盲测总第 1"],
        ["模型底座与结构", "基于 Qwen3-ASR 的独立单模型，直接听音出字", "8 个不同特长的常驻模型 + 1 个可切换 Audio-GER 纠错外挂"],
        ["大小与占用显存", "20.4 亿参数 · 文件 4.08 GB · 普通单卡能跑", "203.9 亿参数 · 常驻 39.01 GB，最高要占 58.98 GB"],
        ["推荐硬件配置", "主流消费级或中端显卡即可流畅运行", "必须使用 80 GB 超大显存的专业计算卡"],
        ["处理速度有多快", "1 秒处理约 290 秒音频（NVIDIA H200 实测）", "1 秒处理约 81.6 秒音频（NVIDIA A800 实测，极吵仅 9.4 秒）"],
        ["支持什么语言", "只验证过英语 · 离线短句或切段音频", "只验证过英语 · 离线短句或切段音频"],
        ["能不能免费商用", "可以！纯净的 Apache-2.0 开源协议，商用放心", "不行！混入了 NVIDIA RE-USE 非商用降噪组件，商用得替换"],
    ]
    tbl_sh = slide.shapes.add_table(len(rows) + 1, 3, Inches(MARGIN_X), Inches(2.66), Inches(CONTENT_W), Inches(2.60))
    tbl = tbl_sh.table
    for ci, cw in enumerate([1.85, 5.12, 5.403]):
        tbl.columns[ci].width = Inches(cw)

    tbl.rows[0].height = Inches(0.34)
    for ci, h in enumerate(headers):
        style_table_cell(tbl.cell(0, ci), h, size=8.4, bold=True, color=C_WHITE,
                         bg=C_RED_DARK if ci == 2 else C_NAVY,
                         align=PP_ALIGN.LEFT, border_hex="FFFFFF", pad_lr=0.07)
    for ri, rdata in enumerate(rows):
        tbl.rows[ri + 1].height = Inches(0.323)
        is_lic, is_lang = (ri == 6), (ri == 5)
        for ci, val in enumerate(rdata):
            bg = C_AMBER_BG if (is_lic and ci == 2) else (C_GREEN_BG if (is_lic and ci == 1) else (C_RED_PALE if (is_lang and ci > 0) else (C_BG_LIGHT if ri % 2 == 1 else C_WHITE)))
            fg = C_AMBER_TXT if (is_lic and ci == 2) else (C_GREEN_TXT if (is_lic and ci == 1) else (C_RED_DARK if (is_lang and ci > 0) else (C_BLACK if ci == 0 else C_TEXT)))
            style_table_cell(tbl.cell(ri + 1, ci), val, size=8.0,
                             bold=(ci == 0) or (is_lic and ci > 0),
                             color=fg, bg=bg, align=PP_ALIGN.LEFT, pad_lr=0.07)

    # 4 plain-language limitation cards
    bcards = [
        ("不能边说边出字", "没有实时流式能力", "只适合录完音再整段转写，不适合实时字幕", C_NAVY),
        ("不分谁说了哪句话", "没有时间戳与说话人区分", "做会议纪要需要自己额外接辅助工具", C_NAVY),
        ("长录音需要自己切段", "没有内置超长音频解码", "比如财报长电话会被提前切成 341 小段", C_RED),
        ("每次结果略有微小差别", "半精度批处理存在小波动", "不同分组批次间词错率会差约 0.05 个百分点", C_RED),
    ]
    bw = (CONTENT_W - 0.45) / 4
    for i, (t, s, d, col) in enumerate(bcards):
        bx = MARGIN_X + i * (bw + 0.15)
        add_rect(slide, bx, 5.44, bw, 0.98, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.75)
        add_rect(slide, bx, 5.44, 0.055, 0.98, fill=col, border=None)
        add_textbox(slide, bx + 0.14, 5.54, bw - 0.24, 0.24, text=t, font_size=9.0, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, bx + 0.14, 5.81, bw - 0.24, 0.20, text=s, font_size=7.6, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, bx + 0.14, 6.04, bw - 0.24, 0.28, text=d, font_size=7.3, color=C_SUB, margin=(0, 0, 0, 0))


def build_slide_04_architecture(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="系统架构：轻量单模型打底，旗舰版用“三级会诊”动态派单",
        tldr="旗舰版像医院分级诊疗——清晰简单的录音秒放行，吵闹或有争议的难句才层层升级请专家团会诊。",
        page_num=4,
        chapter_idx=0,
        takeaway="把不同脾气的模型组合在一起并按难度派单，既能压住最难场景的错误率，又不会拖慢大多数简单录音的处理速度。",
    )

    lx, lw = MARGIN_X, 6.85

    # Top-left: single model training chain
    add_rect(slide, lx, 1.24, lw, 1.22, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.8)
    add_textbox(slide, lx + 0.16, 1.32, 6.2, 0.22, text="① 单模型轻量版是怎么炼成的？（基于 Qwen3-ASR，20.4 亿参数，独立可用）",
                font_size=8.8, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    chain = [
        ("Qwen3-ASR-1.7B", "开源 52 语种底座"),
        ("Musci-ASR-1019", "上游英文微调起点"),
        ("SURE-Tagger 选数", "挑好数据再精练"),
        ("READ 强化学习", "把听音标准练进去"),
        ("aispeech-ASR-1206", "4.08 GB 独立部署"),
    ]
    cw_c = 1.20
    for i, (ct, cs) in enumerate(chain):
        cx = lx + 0.125 + i * (cw_c + 0.15)
        add_rect(slide, cx, 1.63, cw_c, 0.66, fill=C_WHITE, border=C_RED if i in (2, 3) else C_NAVY_BORDER, border_pt=0.9)
        add_textbox(slide, cx + 0.02, 1.69, cw_c - 0.04, 0.26, text=ct, font_size=6.5, bold=True,
                    color=C_RED_DARK if i in (2, 3) else C_NAVY, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_textbox(slide, cx + 0.02, 1.96, cw_c - 0.04, 0.26, text=cs, font_size=6.2, color=C_SUB, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        if i < 4:
            add_arrow_right(slide, cx + cw_c + 0.015, 1.91, 0.12, 0.10, C_NAVY)

    # Bottom-left: 3-stage hospital triage cascade
    add_rect(slide, lx, 2.58, lw, 3.84, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.8)
    add_rect(slide, lx, 2.58, lw, 0.34, fill=C_NAVY, border=None)
    add_textbox(slide, lx + 0.16, 2.58, lw - 0.32, 0.34, text="② 旗舰集成版的“三级会诊”流程（每条录音单独判断，绝不偷看别句）",
                font_size=8.8, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    stages = [
        ("第一级\n初诊", "两位风格不同的主力先各自写答案", C_NAVY,
         "aispeech-ASR-1206（基于 Qwen3-ASR） + Whisper 加速版（thewhisper-large-v3-turbo）",
         "两人写的字一模一样 → 当场交卷！干净演讲集速度高达 149.8 倍实时", 0.86),
        ("第二级\n复诊", "意见不合时，请第三位裁判投票并查噪声", C_NAVY,
         "追加 ishiki-asr-1.0 开源识别模型；同时用内联测噪工具评估背景有多吵",
         "三人里有两人一致且不算太吵 → 交卷；如果太吵（信噪比低于 10 分贝）必须升级", 0.86),
        ("第三级\n专家会诊", "降噪多视角重听 + 合成模型反向验音 + 词级投票", C_RED,
         "• 较吵（信噪比低于 8 分贝）：先用 NVIDIA RE-USE 与 TF-GridNetV3 降噪，再请多位专家重听；\n• 极吵（信噪比低于 5 分贝）：加用 TIMUSE / Dream-GSR 只做验音参考，并开 Audio-GER 纠错",
         "把正向专家打分与反向合成验音分合并，按每个词逐一对齐投票定出最终答案", 1.24),
    ]
    sy = 3.04
    for idx, (st, sname, acc, body, foot, sh) in enumerate(stages):
        add_rect(slide, lx + 0.18, sy, lw - 0.36, sh, fill=C_RED_PALE if idx == 2 else C_WHITE,
                 border=C_RED_MID if idx == 2 else C_BORDER, border_pt=0.85)
        add_rect(slide, lx + 0.18, sy, 0.90, sh, fill=acc, border=None)
        add_textbox(slide, lx + 0.18, sy, 0.90, sh, text=st, font_size=8.4, bold=True, color=C_WHITE,
                    align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.18, margin=(0, 0, 0, 0))
        add_textbox(slide, lx + 1.20, sy + 0.08, lw - 1.56, 0.24, text=sname, font_size=9.1, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, lx + 1.20, sy + 0.33, lw - 1.56, sh - 0.62, text=body, font_size=7.4, color=C_TEXT,
                    line_spacing=1.22, margin=(0, 0, 0, 0))
        add_textbox(slide, lx + 1.20, sy + sh - 0.28, lw - 1.56, 0.22, text=foot, font_size=6.9, bold=True,
                    color=C_RED_DARK if idx == 2 else C_NAVY, margin=(0, 0, 0, 0))
        sy += sh + 0.15

    # Right: Plain-Chinese roster of 8+1 models
    rx = lx + lw + 0.22
    rw = CONTENT_W - lw - 0.22
    add_textbox(slide, rx, 1.24, rw, 0.25, text="专家团全名单（8 个常驻模型 + 1 个外挂模块，203.9 亿参数）",
                font_size=8.6, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))

    mheaders = ["成员", "用大白话说它的分工", "商用许可"]
    mrows = [
        ["aispeech-ASR-1206", "基于 Qwen3-ASR（20.4 亿）：初诊主力与核心打分", "可商用"],
        ["Whisper 加速版", "thewhisper-large-v3-turbo：初诊对照 + 正向打分", "可商用*"],
        ["ishiki-asr-1.0", "含 Parakeet 架构：复诊裁判 + 会诊多路补充候选", "可商用*"],
        ["IBM Granite", "granite-speech-5.0-2b：另一路语音大模型补充打分", "可商用"],
        ["TF-GridNetV3", "负责测出环境吵不吵，并做第一路降噪", "可商用*"],
        ["NVIDIA RE-USE", "极轻 961 万参数：做第二路主力降噪加速", "禁止商用!"],
        ["Fun-CosyVoice3", "0.5B 语音合成模型：照着候选字读一遍反向验音", "可商用"],
        ["TIMUSE / Dream-GSR", "1.62 亿轻量修复版：极吵时只当第三路验音参考", "可商用"],
        ["Audio-GER 外挂", "158 MB 纠错小模块：平时关着，极吵（<5 分贝）才开", "可商用"],
    ]
    tbl_sh = slide.shapes.add_table(len(mrows) + 1, 3, Inches(rx), Inches(1.52), Inches(rw), Inches(4.06))
    tbl = tbl_sh.table
    tbl.columns[0].width = Inches(1.78)
    tbl.columns[1].width = Inches(2.66)
    tbl.columns[2].width = Inches(0.863)
    tbl.rows[0].height = Inches(0.35)
    for ci, h in enumerate(mheaders):
        style_table_cell(tbl.cell(0, ci), h, size=7.6, bold=True, color=C_WHITE, bg=C_NAVY,
                         align=PP_ALIGN.LEFT if ci < 2 else PP_ALIGN.CENTER, border_hex="1F3A5F", pad_lr=0.03)
    for ri, rdata in enumerate(mrows):
        tbl.rows[ri + 1].height = Inches(0.412)
        is_ban = (ri == 5)
        is_gsr = (ri == 7)
        for ci, val in enumerate(rdata):
            bg = C_AMBER_BG if (is_ban and ci == 2) else (C_RED_PALE if is_gsr else (C_BG_LIGHT if ri % 2 == 1 else C_WHITE))
            fg = C_AMBER_TXT if (is_ban and ci == 2) else (C_RED_DARK if (is_gsr and ci == 0) else C_TEXT)
            style_table_cell(tbl.cell(ri + 1, ci), val, size=7.0, bold=(ci == 0) or (is_ban and ci == 2),
                             color=fg, bg=bg, align=PP_ALIGN.LEFT if ci < 2 else PP_ALIGN.CENTER, pad_lr=0.03)

    add_rect(slide, rx, 5.72, rw, 0.70, fill=C_AMBER_BG, border=C_AMBER_BORDER, border_pt=0.7)
    add_textbox(slide, rx + 0.12, 5.78, rw - 0.24, 0.58,
                text="许可说明：带“*”号的可商用但需保留原作者署名；NVIDIA RE-USE 降噪模型为非商用协议，如果我们商用必须换成自家或 Apache-2.0 开源降噪器。",
                font_size=7.3, color=C_AMBER_TXT, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.22, margin=(0, 0, 0, 0))


def build_slide_05_leaderboard(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="榜单战绩：公开榜开源第一，未公开盲测更击败全部 89 个对手",
        tldr="最硬核的成绩不是公开考题，而是在完全看不见题目的 2 个盲测集上拿下全榜总第一，打消“背题刷榜”疑虑。",
        page_num=5,
        chapter_idx=0,
        takeaway="旗舰集成版在真实难听场景（强噪声与自然对话）拉开的差距最大，证明实力经得起盲测检验。",
    )

    add_image_fit(
        slide, FIG_DIR / "chart_leaderboard_overview.png",
        MARGIN_X, 1.24, 7.65, 5.14,
        pad=0.05, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="图：左图核对总分怎么算出来（公开 7 集和盲测 2 集加权平均正好 4.70%）；右图看 7 个公开测试集逐项对比，强噪声集直降 2.10 个百分点。",
        caption_h=0.28, caption_size=7.1,
    )

    rx = MARGIN_X + 7.85
    rw = CONTENT_W - 7.85

    kpis = [
        ("4.70%", "开源第 1 / 全榜第 2", "62 个开放权重对手里排第 1；含闭源商业接口的 89 强排第 2", C_RED),
        ("6.89%", "盲测总榜第 1 名", "2 个未公开盲测集打败全部 89 个对手，自然对话单项 11.41% 第 1", C_NAVY),
        ("5.30%", "轻量版（基于 Qwen3-ASR）第 2", "公开 7 集 4.74% 且速度 290 倍；VoiceCodeBench 编程专有名词匹配率 89.88%", C_RED_DARK),
    ]
    for i, (val, lab, sub, col) in enumerate(kpis):
        ky = 1.24 + i * 0.96
        add_rect(slide, rx, ky, rw, 0.85, fill=C_RED_PALE if i == 0 else C_BG_LIGHT,
                 border=C_RED_MID if i == 0 else C_BORDER, border_pt=0.8)
        add_rect(slide, rx, ky, 0.06, 0.85, fill=col, border=None)
        add_textbox(slide, rx + 0.14, ky + 0.08, 1.22, 0.34, text=val, font_size=15.8, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, rx + 1.38, ky + 0.13, rw - 1.50, 0.24, text=lab, font_size=8.4, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, rx + 0.14, ky + 0.48, rw - 0.26, 0.30, text=sub, font_size=7.2, color=C_SUB, line_spacing=1.18, margin=(0, 0, 0, 0))

    add_textbox(slide, rx, 4.22, rw, 0.24, text="旗舰集成版：额外 5 项测试成绩一览",
                font_size=8.7, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
    eh = ["额外测试集", "词错误率", "实时速度"]
    er = [
        ["安静朗读测试集", "0.89%", "118.9 倍"],
        ["较难朗读测试集", "1.81%", "67.8 倍"],
        ["全部 9 集汇总平均", "3.463%", "69.1 倍*"],
        ["去噪版干净测试集", "3.74%", "72.2 倍"],
        ["编程语音测试集", "4.42%†", "47.8 倍"],
    ]
    tbl_sh = slide.shapes.add_table(len(er) + 1, 3, Inches(rx), Inches(4.50), Inches(rw), Inches(1.64))
    tbl = tbl_sh.table
    tbl.columns[0].width = Inches(2.40)
    tbl.columns[1].width = Inches(1.08)
    tbl.columns[2].width = Inches(1.043)
    tbl.rows[0].height = Inches(0.28)
    for ci, h in enumerate(eh):
        style_table_cell(tbl.cell(0, ci), h, size=7.5, bold=True, color=C_WHITE, bg=C_NAVY,
                         align=PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER, border_hex="1F3A5F", pad_lr=0.04)
    for ri, row in enumerate(er):
        tbl.rows[ri + 1].height = Inches(0.272)
        hi = (ri == 2)
        for ci, val in enumerate(row):
            style_table_cell(tbl.cell(ri + 1, ci), val, size=7.5, bold=(hi or ci == 1),
                             color=C_RED_DARK if hi else C_TEXT,
                             bg=C_RED_PALE if hi else (C_BG_LIGHT if ri % 2 == 1 else C_WHITE),
                             align=PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER, pad_lr=0.04)

    add_textbox(slide, rx, 6.18, rw, 0.24, text="注：* 为各集速度简单平均；† 按另一套严格计分口径为 5.48%。",
                font_size=6.9, color=C_MUTED, margin=(0, 0, 0, 0))


def build_slide_06_challenges_map(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="如何做到 4.70%？四大拦路虎与三篇论文的“接力破局”",
        tldr="传统语音识别卡在乱选数据、盲目自信、极吵乱编、太慢太贵四个痛点，思必驰用三篇论文加三级会诊逐个击破。",
        page_num=6,
        chapter_idx=1,
        takeaway="三篇论文不是拼盘凑数，而是分别守住了“训练选数据、识别后验音、极吵防乱编”三道关口，缺一不可。",
    )

    lx, lw = MARGIN_X, 4.65
    add_rect(slide, lx, 1.24, lw, 5.18, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.8)
    add_rect(slide, lx, 1.24, lw, 0.36, fill=C_NAVY, border=None)
    add_textbox(slide, lx + 0.16, 1.24, lw - 0.32, 0.36, text="想冲全球第一，必须越过的四个拦路虎",
                font_size=9.2, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    challs = [
        ("1", "数据层：挑不对练习题，练多反而变差", "随手挑 1 小时录音去练，模型根本没补到弱项；只看整体平均分，也发现不了“短录音加极吵”这种崩溃死角。", C_NAVY),
        ("2", "校验层：模型盲目自信，只看文字不听音", "识别模型常对错答案自信满满；纯文字纠错只看句顺不顺，听不见发音对不对；吵闹时简单投票还会被最弱模型带偏。", C_RED),
        ("3", "极吵层：强行修音反而“帮倒忙乱编字”", "背景太吵（信噪比低于 5 分贝）时，语音修复模型虽能把声音修好听，但直接拿去写字可能会悄悄改掉原话。", C_NAVY),
        ("4", "工程层：全靠大家伙会慢到没法用", "203.9 亿参数全部跑一遍太慢太贵，必须把好钢用在刀刃上——简单句快速放行，难句才请重武器。", C_RED),
    ]
    for i, (num, t, d, col) in enumerate(challs):
        cy = 1.74 + i * 1.14
        add_rect(slide, lx + 0.16, cy, lw - 0.32, 1.00, fill=C_WHITE, border=C_BORDER, border_pt=0.75)
        add_rect(slide, lx + 0.16, cy, 0.055, 1.00, fill=col, border=None)
        add_badge(slide, lx + 0.30, cy + 0.16, num, size=0.25, bg=col, font_size=8.8)
        add_textbox(slide, lx + 0.64, cy + 0.14, lw - 0.90, 0.25, text=t, font_size=8.9, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, lx + 0.64, cy + 0.43, lw - 0.90, 0.50, text=d, font_size=7.6, color=C_TEXT, line_spacing=1.22, margin=(0, 0, 0, 0))

    rx = lx + lw + 0.24
    rw = CONTENT_W - lw - 0.24
    add_textbox(slide, rx, 1.24, rw, 0.26, text="接力破局总表：每项技术解决了啥问题、带来什么实打实好处？",
                font_size=9.0, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))

    headers = ["技术 / 对应论文", "专门治哪个痛点", "思必驰怎么用上的", "带来什么量化好处"]
    rows = [
        ["SURE-Tagger\n（数据贴标签法）\n2026 年底",
         "拦路虎 ①\n乱挑数据反而拖垮模型、找不到崩溃角落",
         "给每条录音开五维标准化“体检单”，专门挑出短板数据用来微调 Qwen3-ASR 轻量主力",
         "找错因能力提升 15.8 倍；只用 1 小时精准数据就少错 14.3%"],
        ["READ\n（反向听音校验法）\n2026 年中",
         "拦路虎 ②\n盲目自信、不听声音、吵闹时投票被带偏",
         "训练时当奖惩老师教 Qwen3-ASR 主力；推理时请 Fun-CosyVoice3 和三大识别模型联合投票",
         "论文最高少错 21.46%；旗舰版公开 7 集再降 0.13、强噪声直降 0.84 个百分点"],
        ["TIMUSE\n（两步语音修复法）\n2026 年 10 月",
         "拦路虎 ③\n极吵时声音听不清，修完直转又怕乱编字",
         "把 TIMUSE 压缩到 1.62 亿（Dream-GSR），严禁直接写字，只在极吵时当第三路验音参考",
         "国际增强评测 12 项全第 1；旗舰版强噪声再少错且干净句 0 秒额外耗时"],
        ["三级会诊工程\n（系统级派单优化）\n免编译离线跑",
         "拦路虎 ④\n大家伙太慢太贵、安装环境容易报错",
         "第一级秒放行、第二级查噪声、第三级重会诊；自研免编译加速核与小外挂",
         "汇总 81.6 倍实时速度（最干净达 149.8 倍），单进程离线可复核"],
    ]
    tbl_sh = slide.shapes.add_table(5, 4, Inches(rx), Inches(1.54), Inches(rw), Inches(4.02))
    tbl = tbl_sh.table
    for ci, w in enumerate([1.56, 1.54, 2.24, 2.143]):
        tbl.columns[ci].width = Inches(w)

    tbl.rows[0].height = Inches(0.36)
    for ci, h in enumerate(headers):
        style_table_cell(tbl.cell(0, ci), h, size=7.9, bold=True, color=C_WHITE, bg=C_NAVY,
                         align=PP_ALIGN.LEFT, border_hex="1F3A5F", pad_lr=0.05)
    for ri, rdata in enumerate(rows):
        tbl.rows[ri + 1].height = Inches(0.915)
        bg = C_RED_PALE if ri in (1, 2) else (C_BG_LIGHT if ri == 3 else C_WHITE)
        for ci, val in enumerate(rdata):
            style_table_cell(tbl.cell(ri + 1, ci), val, size=7.6,
                             bold=(ci == 0) or (ci == 3 and ri < 3),
                             color=C_RED_DARK if (ci == 0 and ri in (1, 2)) else (C_NAVY if ci == 0 else C_TEXT),
                             bg=bg, align=PP_ALIGN.LEFT,
                             border_hex="F6C8CA" if ri in (1, 2) else "D9D9D9", pad_lr=0.05)

    add_rect(slide, rx, 5.70, rw, 0.72, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.75)
    flow_nodes = ["① 体检挑好数据", "② 强化练好主力", "③ 双向验音投票", "④ 极吵解耦参考"]
    nw = 1.52
    for i, fn in enumerate(flow_nodes):
        nx = rx + 0.16 + i * (nw + 0.34)
        add_pill(slide, nx, 5.90, nw, 0.32, fn, fg=C_WHITE, bg=C_RED if i in (1, 2) else C_NAVY,
                 border=C_RED if i in (1, 2) else C_NAVY, font_size=7.4)
        if i < 3:
            add_arrow_right(slide, nx + nw + 0.08, 6.00, 0.18, 0.12, C_NAVY)


def build_slide_07_sure_pipeline(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="拆解 SURE-Tagger（上）：用哪几个小专家替代自由描述，大模型怎么校验？",
        tldr="抛弃“一句话自由描述”，改用 4 类轻量小专家先分工取证，经 90% 语种规则核对后交 DeepSeek-V4-Pro 一次填好体检表。",
        page_num=7,
        chapter_idx=1,
        takeaway="小专家干听觉感知、大模型干汇总裁决——总大小仅 39.1 亿且每条按需启动，语种准确率从 88.90% 飙到 98.62%。",
    )

    lx, lw = MARGIN_X, 5.95
    add_image_fit(
        slide, FIG_DIR / "fig_sure_overview.png",
        lx, 1.24, lw, 3.22,
        pad=0.05, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="论文原图大白话解读：左边 4 类轻量小工具分别取证，中间核对冲突后汇总成表，右边即可跨库组合查模型短板。",
        caption_h=0.28, caption_size=6.9,
    )

    add_textbox(slide, lx, 4.54, lw, 0.23, text="替代“自由描述”的轻量小专家全名单（总唯一 39.1 亿，每条启动 19.5–31.1 亿）",
                font_size=8.1, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
    shdr = ["小专家名称", "干什么活（取代哪类模糊描述）", "什么时候启动"]
    srows = [
        ["FireRedLID", "先听出这段录音是哪种语言（中文/英文/其他）", "每条必跑（分派总管）"],
        ["MOSS-Diarize", "把说话人切开，输出几个人、抢话重叠与文字草稿", "判为中文或英文时"],
        ["DiariZen", "多语种说话人切分，同样标出人数与切换停顿", "判为其他语种时"],
        ["FireRedAED + 物理测算", "听背景音乐/笑声/噪音，并测时长、静音与回声", "每条必跑（声学取证）"],
    ]
    tbl_sh = slide.shapes.add_table(5, 3, Inches(lx), Inches(4.80), Inches(lw), Inches(1.60))
    tbl = tbl_sh.table
    for ci, w in enumerate([1.58, 2.94, 1.43]):
        tbl.columns[ci].width = Inches(w)
    tbl.rows[0].height = Inches(0.30)
    for ci, h in enumerate(shdr):
        style_table_cell(tbl.cell(0, ci), h, size=7.1, bold=True, color=C_WHITE, bg=C_NAVY,
                         align=PP_ALIGN.LEFT, border_hex="1F3A5F", pad_lr=0.04)
    for ri, rdata in enumerate(srows):
        tbl.rows[ri + 1].height = Inches(0.325)
        for ci, val in enumerate(rdata):
            style_table_cell(tbl.cell(ri + 1, ci), val, size=6.9, bold=(ci == 0),
                             color=C_NAVY if ci == 0 else C_TEXT,
                             bg=C_BG_LIGHT if ri % 2 == 1 else C_WHITE,
                             align=PP_ALIGN.LEFT, pad_lr=0.04)

    rx = lx + lw + 0.24
    rw = CONTENT_W - lw - 0.24

    add_rect(slide, rx, 1.24, rw, 1.84, fill=C_WHITE, border=C_BORDER, border_pt=0.8)
    add_rect(slide, rx, 1.24, 0.06, 1.84, fill=C_NAVY, border=None)
    add_pill(slide, rx + 0.18, 1.38, 1.62, 0.23, "校验第 1 步 · 规则核对", fg=C_WHITE, bg=C_NAVY, border=C_NAVY, font_size=6.8)
    add_textbox(slide, rx + 1.90, 1.36, rw - 2.08, 0.26, text="90% 转写文字 vs 语种初判冲突检查",
                font_size=9.0, bold=True, color=C_BLACK, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_textbox(slide, rx + 0.18, 1.72, rw - 0.34, 1.24,
                text="如果转写出的文字里超过 90% 都是同一种语言，却和 FireRedLID 初判不一样：\n• 同属一个分人工具组（如中英互判）：按转写文字自动修正语种；\n• 跨工具组大冲突（如中文误判成法语）：老老实实把语种填成“不确定”，绝不瞎改，并保留全部原始证据方便人工追查。",
                font_size=7.9, color=C_TEXT, line_spacing=1.28, margin=(0, 0, 0, 0))

    add_rect(slide, rx, 3.20, rw, 1.96, fill=C_RED_PALE, border=C_RED_MID, border_pt=0.85)
    add_rect(slide, rx, 3.20, 0.06, 1.96, fill=C_RED, border=None)
    add_pill(slide, rx + 0.18, 3.34, 1.62, 0.23, "校验第 2 步 · 大模型拍板", fg=C_WHITE, bg=C_RED, border=C_RED, font_size=6.8)
    add_textbox(slide, rx + 1.90, 3.32, rw - 2.08, 0.26, text="DeepSeek-V4-Pro 单次汇总填表",
                font_size=9.0, bold=True, color=C_RED_DARK, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_textbox(slide, rx + 0.18, 3.68, rw - 0.34, 1.36,
                text="• 怎么调用：把 4 类小专家的原始观察 + 冲突核对记录 + 表格字段规则，打包交给 DeepSeek-V4-Pro，只调 1 次就输出完整五维体检表（19 个固定属性 + 10 项补充描述）；\n• 严守“三态原则”：确定有填值、确定无填“否/空”、证据不够一律填“不确定”；\n• 不靠它直接听音瞎猜：它只负责“看证据严谨填表”，比端到端自由描述模型稳得多。",
                font_size=7.8, color=C_TEXT, line_spacing=1.26, margin=(0, 0, 0, 0))

    mini = [
        ("88.90% → 98.62%", "语种识别准确率", "加入大模型汇总裁决后 +9.72 点", C_RED),
        ("25 / 29 项第 1", "Tag-Bench 真实榜", "合成榜 24/29 第 1 · 盲评胜率 79.5%", C_NAVY),
        ("5.6% vs 78.3%", "“不确定”拒答率", "远低于自由描述，绝非交白卷刷分", C_RED_DARK),
    ]
    mw = (rw - 0.20) / 3
    for i, (v, l, s, c) in enumerate(mini):
        mx = rx + i * (mw + 0.10)
        add_rect(slide, mx, 5.30, mw, 1.10, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.75)
        add_rect(slide, mx, 5.30, mw, 0.05, fill=c, border=None)
        add_textbox(slide, mx + 0.06, 5.44, mw - 0.12, 0.28, text=v, font_size=9.5, bold=True, color=c, align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))
        add_textbox(slide, mx + 0.06, 5.76, mw - 0.12, 0.22, text=l, font_size=7.4, bold=True, color=C_BLACK, align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))
        add_textbox(slide, mx + 0.06, 6.00, mw - 0.12, 0.30, text=s, font_size=6.5, color=C_SUB, align=PP_ALIGN.CENTER, line_spacing=1.15, margin=(0, 0, 0, 0))


def build_slide_08_sure_selection(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="拆解 SURE-Tagger（下）：如何精准挑出难样本，并练进 Qwen3-ASR 主力？",
        tldr="只看声音属性聚出 6 类环境，哪类错得越惨抽样权重就按平方放大，凑满 1 小时微调就能稳降 14.3%。",
        page_num=8,
        chapter_idx=1,
        takeaway="原论文用 1 小时实验验证“挑对短板数据比乱训强百倍”；思必驰用同一套筛选逻辑打磨出了 aispeech-ASR-1206 主力底座。",
    )

    add_rect(slide, MARGIN_X, 1.24, CONTENT_W, 1.38, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.8)
    add_textbox(slide, MARGIN_X + 0.18, 1.32, 10.5, 0.24, text="SURE-Tagger 定向挑选“难样本”的 4 步标准流程（完全不看考题或数据集名字）",
                font_size=8.8, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    steps = [
        ("① 备好隔离候选池", "准备 10,000 条未测录音", "与 1,000 条评测集完全隔开，全部先打上五维体检表", C_NAVY),
        ("② 按声音特征聚类", "仅用 23 项音频属性分 6 类", "不含语种/文字/错率，自动聚出“短且吵”“极短稀疏”等簇", C_NAVY),
        ("③ 算出每类错多惨", "错率平方加权（越惨越优先）", "权重 = (该类错误率 + 0.001)²，短板簇被抽中概率暴涨", C_RED),
        ("④ 无放回抽满预算", "凑够 1 小时（3,600 秒）微调", "不重复抓同一条录音，直接全参微调 1 轮补齐短板", C_RED),
    ]
    sw, gap = 2.74, 0.34
    for i, (t, s, d, col) in enumerate(steps):
        sx = MARGIN_X + 0.19 + i * (sw + gap)
        add_rect(slide, sx, 1.62, sw, 0.88, fill=C_WHITE, border=col, border_pt=1.0, rounded=True)
        add_rect(slide, sx, 1.62, sw, 0.27, fill=col, border=None)
        add_textbox(slide, sx, 1.62, sw, 0.27, text=t, font_size=7.9, bold=True, color=C_WHITE,
                    align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        tb_s = add_textbox(slide, sx + 0.08, 1.92, sw - 0.16, 0.54, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_rich_para(tb_s.text_frame, [(s, 7.2, True, col)], first=True, align=PP_ALIGN.CENTER, line_spacing=1.14, space_after=1.5)
        add_rich_para(tb_s.text_frame, [(d, 6.4, False, C_SUB)], first=False, align=PP_ALIGN.CENTER, line_spacing=1.14, space_after=0)
        if i < 3:
            add_arrow_right(slide, sx + sw + 0.08, 1.99, 0.18, 0.12, C_RED if i == 2 else C_NAVY)

    lx, lw = MARGIN_X, 6.95
    add_image_fit(
        slide, FIG_DIR / "chart_sure_finetune_1h.png",
        lx, 2.74, lw, 3.66,
        pad=0.05, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="论文实验实测：同样 1 小时预算，Qwen3-ASR-1.7B 只有 SURE-Tagger 挑数稳降到 4.71%（−14.3%）；换 Whisper-small 同样稳降 14.1%。",
        caption_h=0.28, caption_size=6.9,
    )

    rx = lx + lw + 0.24
    rw = CONTENT_W - lw - 0.24
    add_rect(slide, rx, 2.74, rw, 1.60, fill=C_WHITE, border=C_BORDER, border_pt=0.8)
    add_rect(slide, rx, 2.74, 0.06, 1.60, fill=C_NAVY, border=None)
    add_textbox(slide, rx + 0.16, 2.84, rw - 0.30, 0.24, text="原论文证明的 3 个硬核结果",
                font_size=9.1, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    tb = add_textbox(slide, rx + 0.16, 3.12, rw - 0.30, 1.14, margin=(0, 0, 0, 0))
    for j, t in enumerate([
        "定位错因能力提升 15.8 倍：解释力 0.348 对比自由描述 0.022，一眼抓出“短于 3 秒 + 空白杂音”崩溃（错率 83.8%）。",
        "零考题泄漏也赢最猛：只靠候选池自己估错率就稳降 14.3%，3 次重复全赢（波动仅 ±0.08）。",
        "反面教训极醒目：随机乱抓让强模型变差 12.3%，按自由描述挑数更是飙高 24.4%。",
    ]):
        add_rich_para(tb.text_frame, [("▸ ", 7.6, True, C_NAVY), (t, 7.5, False, C_TEXT)],
                      first=(j == 0), line_spacing=1.22, space_after=4.5)

    add_rect(slide, rx, 4.48, rw, 1.92, fill=C_RED_PALE, border=C_RED_MID, border_pt=0.85)
    add_rect(slide, rx, 4.48, 0.06, 1.92, fill=C_RED, border=None)
    add_textbox(slide, rx + 0.16, 4.58, rw - 0.30, 0.24, text="原论文怎么结合进思必驰 ASR？",
                font_size=9.2, bold=True, color=C_RED_DARK, margin=(0, 0, 0, 0))
    tb2 = add_textbox(slide, rx + 0.16, 4.88, rw - 0.30, 1.44, margin=(0, 0, 0, 0))
    for j, (tag, txt) in enumerate([
        ("数据筛选阶段：", "用 SURE-Tagger 体检表精选内部英语与伪标注语料，搭配 8 个公开训练集（严查与所有测试集零重叠）。"),
        ("底座训练阶段：", "拿筛选好的高质量数据对上游 Musci-ASR-qwen-1019（源于 Qwen3-ASR-1.7B）做阶段一全参有监督微调。"),
        ("带来的直接战果：", "练出 20.4 亿主力单模型 aispeech-ASR-1206——公开 7 集 4.74%、速度 290 倍，既能独立商用，又是旗舰版最稳的核心支柱。"),
    ]):
        add_rich_para(tb2.text_frame, [(tag, 7.6, True, C_RED_DARK), (txt, 7.5, False, C_TEXT)],
                      first=(j == 0), line_spacing=1.23, space_after=5)


def build_slide_09_read_paper(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="拆解 READ（上）：原论文怎么靠“反向听音”重排多候选与拼接争议段？",
        tldr="READ 原论文专攻推理阶段：不改模型不重训，用冻结 CosyVoice2 把候选字“读回去”比对原声，抓出集束搜索里藏着的好答案。",
        page_num=9,
        chapter_idx=1,
        takeaway="原论文解决的是“推理时从多个候选答案里挑最真的”——而且环境越吵、多候选差距越大，它抓错就越准。",
    )

    lx, lw = MARGIN_X, 6.20
    add_image_fit(
        slide, FIG_DIR / "fig_read_case.png",
        lx, 1.24, lw, 2.74,
        pad=0.05, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="论文原图 1 大白话解读：两条候选文字谁对谁错？曲线突然冒尖峰的地方，就是漏了词或读错了音（不用人工标准答案）。",
        caption_h=0.28, caption_size=6.9,
    )
    add_image_fit(
        slide, FIG_DIR / "fig_read_segment.png",
        lx, 4.10, lw, 2.30,
        pad=0.05, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="论文原图 2 大白话解读：多模型意见一致处直接留着，意见打架的片段按“谁跟原声更像”择优拼接，>98% 合并后都更贴合原声。",
        caption_h=0.28, caption_size=6.9,
    )

    rx = lx + lw + 0.24
    rw = CONTENT_W - lw - 0.24

    add_rect(slide, rx, 1.24, rw, 1.48, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.8)
    add_rect(slide, rx, 1.24, 0.06, 1.48, fill=C_NAVY, border=None)
    add_textbox(slide, rx + 0.16, 1.34, rw - 0.30, 0.24, text="原论文到底解决什么问题？（Interspeech 2026）",
                font_size=9.2, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    add_textbox(slide, rx + 0.16, 1.64, rw - 0.30, 0.98,
                text="• 核心思路：用现成冻结的 CosyVoice2 语音合成模型，按候选文字逐帧算“还原出真实原声的概率”——概率越低违和度越高；\n• 原论文定位：纯推理、免训练评估器，专门解决“识别模型爱盲目自信”和“纯文字打分听不见发音”的老毛病。",
                font_size=7.9, color=C_TEXT, line_spacing=1.28, margin=(0, 0, 0, 0))

    add_rect(slide, rx, 2.86, rw, 2.16, fill=C_WHITE, border=C_BORDER, border_pt=0.8)
    add_rect(slide, rx, 2.86, 0.06, 2.16, fill=C_RED, border=None)
    add_textbox(slide, rx + 0.16, 2.96, rw - 0.30, 0.24, text="原论文的 2 大典型推理用法与硬核成绩",
                font_size=9.2, bold=True, color=C_RED_DARK, margin=(0, 0, 0, 0))
    tb = add_textbox(slide, rx + 0.16, 3.26, rw - 0.30, 1.66, margin=(0, 0, 0, 0))
    for j, (tag, txt) in enumerate([
        ("用法 1 · 集束搜索多候选重排：", "让 Whisper large-v3 用宽集束搜索（宽度 60）吐出前 5 条去重候选，READ 逐条打分挑最优——8 个测试集全胜默认输出！真实场景 SPGISpeech 少错 21.46%、TALCS 混语少错 20.91%、SWBD 对话少错 20.57%、TEDLIUM3 少错 19.43%。"),
        ("用法 2 · 多模型争议片段拼接：", "面对 4 种不同架构模型的输出，按内部注意力路线图找出吵架片段择优拼接——中英混语 TALCS 从传统投票 20.84% 压到 8.22%；0 分贝极吵 LibriSpeech 从 11.53% 压到 4.87%。"),
    ]):
        add_rich_para(tb.text_frame, [(tag, 7.8, True, C_RED_DARK if j == 0 else C_NAVY), (txt, 7.6, False, C_TEXT)],
                      first=(j == 0), line_spacing=1.24, space_after=6)

    k3 = [
        ("0.72 → 0.85", "越吵相关度越高", "从安静升到 0 分贝极吵", C_NAVY),
        ("最高 −21.46%", "前 5 候选重排", "Whisper 8 集全赢默认", C_RED),
        ("4.87% vs 11.53%", "0 分贝极吵拼接", "稳稳反超传统投票法", C_RED_DARK),
    ]
    kw = (rw - 0.20) / 3
    for i, (v, l, s, c) in enumerate(k3):
        kx = rx + i * (kw + 0.10)
        add_rect(slide, kx, 5.18, kw, 1.22, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.75)
        add_rect(slide, kx, 5.18, kw, 0.05, fill=c, border=None)
        add_textbox(slide, kx + 0.06, 5.36, kw - 0.12, 0.30, text=v, font_size=9.9, bold=True, color=c, align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))
        add_textbox(slide, kx + 0.06, 5.72, kw - 0.12, 0.22, text=l, font_size=7.4, bold=True, color=C_BLACK, align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))
        add_textbox(slide, kx + 0.06, 5.98, kw - 0.12, 0.24, text=s, font_size=6.6, color=C_SUB, align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))


def build_slide_10_read_aispeech(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="拆解 READ（下）：思必驰如何一鱼两吃——训练当奖励、推理做双向融合？",
        tldr="相比原论文只在推理重排多候选，思必驰迈出两大步：轻量版把 READ 当强化学习奖励练进权重，旗舰版升级成正反双向联合打分。",
        page_num=10,
        chapter_idx=1,
        takeaway="把“反向听音”练进单模型肚子，上线零额外耗时；在旗舰版再跟正向三架构联手打分，拿下开源与盲测双第一。",
    )

    hw = (CONTENT_W - 0.30) / 2

    add_rect(slide, MARGIN_X, 1.24, hw, 3.86, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.9)
    add_rect(slide, MARGIN_X, 1.24, hw, 0.42, fill=C_NAVY, border=None)
    add_textbox(slide, MARGIN_X + 0.18, 1.24, hw - 0.36, 0.42,
                text="升级 1 · 用在训练端：把 READ 当“强化学习奖励”（轻量单模型）",
                font_size=9.1, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    lnodes = [
        ("Qwen3-ASR 候选", "训练时采样多条回答"),
        ("复合奖励打分", "词错率 + READ 分"),
        ("更新模型权重", "把听音标准练进去"),
    ]
    lw_n = 1.62
    for i, (nt, ns) in enumerate(lnodes):
        nx = MARGIN_X + 0.22 + i * (lw_n + 0.36)
        add_rect(slide, nx, 1.84, lw_n, 0.78, fill=C_WHITE, border=C_RED if i == 1 else C_NAVY_BORDER, border_pt=1.0, rounded=True)
        tb_n = add_textbox(slide, nx + 0.06, 1.88, lw_n - 0.12, 0.70, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_rich_para(tb_n.text_frame, [(nt, 7.8, True, C_RED_DARK if i == 1 else C_NAVY)], first=True, align=PP_ALIGN.CENTER, line_spacing=1.15, space_after=2)
        add_rich_para(tb_n.text_frame, [(ns, 6.7, False, C_SUB)], first=False, align=PP_ALIGN.CENTER, line_spacing=1.15, space_after=0)
        if i < 2:
            add_arrow_right(slide, nx + lw_n + 0.09, 2.16, 0.18, 0.13, C_NAVY)

    add_rect(slide, MARGIN_X + 0.20, 2.80, hw - 0.40, 1.66, fill=C_WHITE, border=C_NAVY_BORDER, border_pt=0.7)
    tb_l = add_textbox(slide, MARGIN_X + 0.34, 2.92, hw - 0.68, 1.44, margin=(0, 0, 0, 0))
    for j, (tag, txt) in enumerate([
        ("和原论文最大区别：", "原论文只在推理时拿它给集束搜索前 5 候选排序；思必驰直接把它搬进第二阶段强化学习（群体序列优化），当成“打分老师”。"),
        ("复合奖励怎么设计：", "同时看“字有没有写对（词错误率奖励）”和“读起来像不像原声（READ 反向听音奖励）”，避免模型只顾讨好字面却听歪发音。"),
        ("怎么调参最稳：", "音频编码器全参数放开训练，语言模型挂轻量微调外挂训练后再无损合并进主权重，得到 aispeech-ASR-1206。"),
    ]):
        add_rich_para(tb_l.text_frame, [(tag, 7.7, True, C_NAVY), (txt, 7.6, False, C_TEXT)],
                      first=(j == 0), line_spacing=1.24, space_after=5)

    add_rect(slide, MARGIN_X + 0.20, 4.58, hw - 0.40, 0.36, fill=C_GREEN_BG, border=C_GREEN_TXT, border_pt=0.65)
    add_textbox(slide, MARGIN_X + 0.30, 4.58, hw - 0.60, 0.36,
                text="核心好处：上线干活完全不用跑合成模型 → 0 额外推理耗时（H200 速度 290 倍）！",
                font_size=7.6, bold=True, color=C_GREEN_TXT, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    rx = MARGIN_X + hw + 0.30
    add_rect(slide, rx, 1.24, hw, 3.86, fill=C_RED_PALE, border=C_RED_MID, border_pt=0.9)
    add_rect(slide, rx, 1.24, hw, 0.42, fill=C_RED, border=None)
    add_textbox(slide, rx + 0.18, 1.24, hw - 0.36, 0.42,
                text="升级 2 · 用在推理端：正反双向四架构联合打分（旗舰集成版）",
                font_size=9.1, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    add_rect(slide, rx + 0.20, 1.82, hw - 0.40, 0.56, fill=C_WHITE, border=C_RED_MID, border_pt=0.75)
    tb_f = add_textbox(slide, rx + 0.28, 1.84, hw - 0.56, 0.52, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_rich_para(tb_f.text_frame, [("总分 = 正向 3 架构打分  +  反向 Fun-CosyVoice3 READ 分", 8.2, True, C_RED_DARK)],
                  first=True, align=PP_ALIGN.CENTER, line_spacing=1.15, space_after=1.5)
    add_rich_para(tb_f.text_frame, [("正向成员：aispeech-ASR-1206  +  IBM Granite  +  Whisper 加速版", 7.0, False, C_SUB)],
                  first=False, align=PP_ALIGN.CENTER, line_spacing=1.15, space_after=0)

    add_rect(slide, rx + 0.20, 2.50, hw - 0.40, 1.96, fill=C_WHITE, border=C_RED_MID, border_pt=0.7)
    tb_r = add_textbox(slide, rx + 0.34, 2.62, hw - 0.68, 1.72, margin=(0, 0, 0, 0))
    for j, (tag, txt) in enumerate([
        ("换了更快的裁判：", "把论文里的 CosyVoice2 升级成 Apache-2.0 可商用的 Fun-CosyVoice3（0.5B），支持显卡高速批量验音。"),
        ("按吵不吵自动调权重：", "• 较干净争议句：0.6×主力 + 0.6×IBM Granite + 0.4×Whisper + 1.0×READ；\n• 较吵句子：大幅加重反向听音话语权（0.08 / 0.08 / 0.04 + 1.0×READ）！"),
        ("省时间巧招 + 词级投票：", "最终分数送进词级对齐投票网定出最优句子；如果第三级大家已经完全一致，直接跳过 READ 不浪费毫秒。"),
    ]):
        add_rich_para(tb_r.text_frame, [(tag, 7.6, True, C_RED_DARK), (txt, 7.5, False, C_TEXT)],
                      first=(j == 0), line_spacing=1.24, space_after=5)

    add_rect(slide, rx + 0.20, 4.58, hw - 0.40, 0.36, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.65)
    add_textbox(slide, rx + 0.30, 4.58, hw - 0.60, 0.36,
                text="实测收益：公开 7 集 4.21% → 4.08% · 强噪声 URGENT 2024 从 7.19% → 6.35%！",
                font_size=7.6, bold=True, color=C_NAVY, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    headers = ["对比维度", "READ 原论文（Interspeech 2026）", "aispeech-ASR-1206（轻量版）", "aispeech-ASR-pro-1212（旗舰版）"]
    rows = [
        ["作用阶段", "只在推理阶段（后处理重排/拼接）", "只在训练阶段（强化学习奖励）", "推理阶段（与 3 家正向模型双向融合）"],
        ["听音裁判模型", "冻结 CosyVoice2", "训练时当奖励老师，上线不需要", "Fun-CosyVoice3（0.5B，可商用）"],
        ["线上额外耗时", "需要额外跑一遍合成模型", "严格 0.00 秒（已练进权重）", "仅争议句触发，一致句直接跳过"],
    ]
    tbl_sh = slide.shapes.add_table(4, 4, Inches(MARGIN_X), Inches(5.26), Inches(CONTENT_W), Inches(1.16))
    tbl = tbl_sh.table
    for ci, w in enumerate([1.55, 3.60, 3.52, 3.703]):
        tbl.columns[ci].width = Inches(w)
    tbl.rows[0].height = Inches(0.29)
    for ci, h in enumerate(headers):
        style_table_cell(tbl.cell(0, ci), h, size=7.4, bold=True, color=C_WHITE,
                         bg=C_RED_DARK if ci == 3 else C_NAVY, align=PP_ALIGN.LEFT, border_hex="FFFFFF", pad_lr=0.05)
    for ri, rdata in enumerate(rows):
        tbl.rows[ri + 1].height = Inches(0.29)
        for ci, val in enumerate(rdata):
            style_table_cell(tbl.cell(ri + 1, ci), val, size=7.2, bold=(ci == 0) or (ci >= 2 and ri == 2),
                             color=C_RED_DARK if (ci == 3 and ri == 0) else (C_NAVY if ci == 0 else C_TEXT),
                             bg=C_BG_LIGHT if ri % 2 == 1 else C_WHITE, align=PP_ALIGN.LEFT, pad_lr=0.05)


def build_slide_11_timuse_paper_scope(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="拆解 TIMUSE（上）：核心两步原理，以及“训练降噪还是推理降噪”？",
        tldr="先把关键问题讲透：思必驰训练识别模型时没有预先降噪，只在旗舰版“推理阶段”按逐句测出的噪声动态开降噪和修复。",
        page_num=11,
        chapter_idx=1,
        takeaway="训练保留真实噪声才能练出抗噪基本功；推理按需请降噪和 TIMUSE 帮忙，才不会误伤干净语音。",
    )

    lx, lw = MARGIN_X, 6.28
    add_image_fit(
        slide, FIG_DIR / "fig_timuse_main.png",
        lx, 1.24, lw, 3.60,
        pad=0.05, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="论文原图大白话解读：上半部先用“看上下文做填空”的文本大模型补回模糊词意；下半部结合原录音音色还原清晰声音。",
        caption_h=0.28, caption_size=6.9,
    )

    tm = [
        ("听感总分第 1", ["URGENT 2026", "全场最高 3.225"], C_RED),
        ("12 项全胜", ["控变量公平对决", "两大评测全第 1"], C_NAVY),
        ("80.61% 上限", ["低于连续派", "UniPASE 86.85%"], C_RED_DARK),
        ("快近 10 倍", ["2 步填空+8 步还原", "1 秒修 9.6 秒"], C_NAVY),
    ]
    mw = (lw - 0.30) / 4
    for i, (v, lines, c) in enumerate(tm):
        mx = lx + i * (mw + 0.10)
        add_rect(slide, mx, 5.02, mw, 1.38, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.75)
        add_rect(slide, mx, 5.02, mw, 0.05, fill=c, border=None)
        add_textbox(slide, mx + 0.06, 5.20, mw - 0.12, 0.30, text=v, font_size=9.2, bold=True, color=c, align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))
        tb_m = add_textbox(slide, mx + 0.06, 5.56, mw - 0.12, 0.68, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        for j, ln in enumerate(lines):
            add_rich_para(tb_m.text_frame, [(ln, 6.8, False, C_SUB)], first=(j == 0), align=PP_ALIGN.CENTER, line_spacing=1.20, space_after=1)

    rx = lx + lw + 0.24
    rw = CONTENT_W - lw - 0.24

    add_rect(slide, rx, 1.24, rw, 0.40, fill=C_RED, border=None)
    add_textbox(slide, rx + 0.16, 1.24, rw - 0.32, 0.40, text="关键追问：训练数据会降噪吗？还是只在推理时降噪？",
                font_size=9.2, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    qa_hdr = ["阶段 / 模型", "用不用降噪 / 修复？", "官方到底怎么做的"]
    qa_rows = [
        ["识别模型训练阶段\n（准备数据时）", "不预先降噪！", "保留含 URGENT 2024 噪声集在内的 8 个公开训练集原声直接训练，让模型自己练出硬核抗噪能力。"],
        ["TIMUSE 自己训练\n（独立的修复模型）", "合成加噪练修复", "用约 378 小时噪声 + 房间回声随机叠加干净录音，专门训练“怎么把烂音修回清晰声音”。"],
        ["轻量单模型推理\naispeech-ASR-1206", "不做降噪！", "直接喂入 16 kHz 原录音出字，换来 H200 上 290 倍超快速度与 Apache-2.0 纯净商用。"],
        ["旗舰集成版推理\naispeech-ASR-pro-1212", "按噪声动态开启！", "每条录音实时测噪，只有达标吵闹句才在推理时启动 2 路降噪（极吵再开第 3 路 TIMUSE 修复）。"],
    ]
    tbl_sh = slide.shapes.add_table(5, 3, Inches(rx), Inches(1.70), Inches(rw), Inches(2.96))
    tbl = tbl_sh.table
    for ci, w in enumerate([1.68, 1.22, 2.953]):
        tbl.columns[ci].width = Inches(w)
    tbl.rows[0].height = Inches(0.32)
    for ci, h in enumerate(qa_hdr):
        style_table_cell(tbl.cell(0, ci), h, size=7.3, bold=True, color=C_WHITE, bg=C_NAVY,
                         align=PP_ALIGN.LEFT, border_hex="1F3A5F", pad_lr=0.04)
    for ri, rdata in enumerate(qa_rows):
        tbl.rows[ri + 1].height = Inches(0.66)
        is_hi = (ri == 3)
        for ci, val in enumerate(rdata):
            style_table_cell(tbl.cell(ri + 1, ci), val, size=7.3, bold=(ci <= 1),
                             color=C_RED_DARK if (is_hi and ci <= 1) else (C_NAVY if ci == 0 else C_TEXT),
                             bg=C_RED_PALE if is_hi else (C_BG_LIGHT if ri % 2 == 1 else C_WHITE),
                             align=PP_ALIGN.LEFT, border_hex="F6C8CA" if is_hi else "D9D9D9", pad_lr=0.04)

    add_rect(slide, rx, 4.84, rw, 1.56, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.8)
    add_rect(slide, rx, 4.84, 0.06, 1.56, fill=C_NAVY, border=None)
    add_textbox(slide, rx + 0.16, 4.96, rw - 0.30, 0.24, text="为什么识别模型训练时千万别提前降噪？",
                font_size=9.1, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    add_textbox(slide, rx + 0.16, 5.26, rw - 0.30, 1.02,
                text="① 提前全量降噪会抹掉真实世界里的背景噪声和失真分布，识别模型反而变“娇气”；\n② 生成式修复（TIMUSE）字词保真上限（80.61%）低于连续派，如果拿去洗训练数据容易把原话悄悄“脑补改错”，污染训练集；\n③ 留到推理阶段按需开启，干净句子 0 损失、极吵难句才享受到修复红利！",
                font_size=7.7, color=C_TEXT, line_spacing=1.26, margin=(0, 0, 0, 0))


def build_slide_12_timuse_noise_routing(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="拆解 TIMUSE（中）：旗舰版用了几个降噪模型，怎么测噪与选模型？",
        tldr="旗舰版常驻 3 个降噪/修复模型，由内存常驻的 TF-GridNetV3 逐句实时测出“信噪比 + 动态范围”，分 4 档决定开几个。",
        page_num=12,
        chapter_idx=1,
        takeaway="每条录音独立测噪、绝不偷看别句或数据集名字——安静句开 0 个飞快放行，极吵句才请齐 3 个降噪修复模型。",
    )

    add_textbox(slide, MARGIN_X, 1.24, CONTENT_W, 0.24, text="旗舰集成版（aispeech-ASR-pro-1212）常驻的 3 个降噪 / 修复模型分工",
                font_size=9.0, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))

    enh_models = [
        ("① TF-GridNetV3（身兼两职）", "测噪总管 + 第 1 路常规降噪", C_NAVY, "可商用（须署名）",
         "• 测噪：实时估算每句话的信噪比与动态范围，决定要不要升级；\n• 降噪：较吵时做第 1 路判别式降噪，并混回 50% 原声防失真。"),
        ("② NVIDIA RE-USE（961 万参数）", "第 2 路主力常规降噪（极轻快）", C_NAVY, "禁止商用！",
         "• 超轻量循环架构，自研免编译显卡加速核完整加载 1,416 个权重；\n• 较吵时做第 2 路降噪（混 50% 原声），既供识别又供验音参考。"),
        ("③ TIMUSE / Dream-GSR（1.62 亿）", "极吵专属生成式修复（只验音）", C_RED, "可商用（Apache/MIT）",
         "• 从 70 亿底座瘦身而来，纯 PyTorch 仅占 3.21 GB 显存；\n• 只在极吵且大家吵架时才开机，绝不直接转写，只供验音打分。"),
    ]
    ew, gap = (CONTENT_W - 0.36) / 3, 0.18
    for i, (mt, msub, col, lic, mdesc) in enumerate(enh_models):
        ex = MARGIN_X + i * (ew + gap)
        add_rect(slide, ex, 1.52, ew, 1.44, fill=C_RED_PALE if i == 2 else C_WHITE,
                 border=C_RED_MID if i == 2 else C_BORDER, border_pt=0.85)
        add_rect(slide, ex, 1.52, ew, 0.055, fill=col, border=None)
        add_textbox(slide, ex + 0.14, 1.66, ew - 1.38, 0.24, text=mt, font_size=8.6, bold=True, color=col, margin=(0, 0, 0, 0))
        add_pill(slide, ex + ew - 1.24, 1.65, 1.12, 0.22, lic,
                 fg=C_AMBER_TXT if "禁" in lic else C_GREEN_TXT,
                 bg=C_AMBER_BG if "禁" in lic else C_GREEN_BG,
                 border=C_AMBER_BORDER if "禁" in lic else C_GREEN_TXT, font_size=6.2)
        add_textbox(slide, ex + 0.14, 1.94, ew - 0.28, 0.20, text=msub, font_size=7.4, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, ex + 0.14, 2.18, ew - 0.28, 0.68, text=mdesc, font_size=7.2, color=C_TEXT, line_spacing=1.22, margin=(0, 0, 0, 0))

    add_rect(slide, MARGIN_X, 3.10, CONTENT_W, 0.68, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.8)
    add_rect(slide, MARGIN_X, 3.10, 0.07, 0.68, fill=C_NAVY, border=None)
    tb_m = add_textbox(slide, MARGIN_X + 0.20, 3.14, CONTENT_W - 0.36, 0.60, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_rich_para(tb_m.text_frame, [
        ("怎么实时判断每句话有多吵？（绝不看别句，也不看数据集名）  ", 8.5, True, C_NAVY),
        ("先让常驻内存的 ", 8.0, False, C_TEXT),
        ("TF-GridNetV3", 8.0, True, C_BLACK),
        (" 把单句录音粗拆出“人声估计”和“残余噪声”，现场算出两个数字：", 8.0, False, C_TEXT),
        ("① 实时信噪比估计（分贝，越低越吵）", 8.0, True, C_RED_DARK),
        ("；", 8.0, False, C_TEXT),
        ("② 声音动态范围（分贝，低于 18 分贝说明底噪把安静段全填满了）", 8.0, True, C_RED_DARK),
        ("。", 8.0, False, C_TEXT),
    ], first=True, line_spacing=1.24, space_after=0)

    add_textbox(slide, MARGIN_X, 3.92, CONTENT_W, 0.24, text="4 档噪声阈值派单表（决定到底开 0 个、2 个，还是全部 3 个降噪修复模型）",
                font_size=9.0, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))

    tiers = [
        ("第 1 档 · 干净放心", "开 0 个降噪", C_GREEN_TXT, C_GREEN_BG,
         ["触发条件：", "初诊两人一致，或", "复诊 2/3 一致且信噪比 ≥ 10 分贝"],
         ["当场交卷！零降噪耗时", "SPGISpeech 达 149.8 倍"]),
        ("第 2 档 · 底噪护栏", "拦截并升级", C_AMBER_TXT, C_AMBER_BG,
         ["触发条件：", "虽 2/3 一致，但句长 ≥ 3 词", "信噪比 < 10 且动态范围 < 18 分贝"],
         ["不准提前交卷！防止", "大家在高底噪下一起错"]),
        ("第 3 档 · 较吵场景", "开 2 个常规降噪", C_NAVY, C_NAVY_PALE,
         ["触发条件：", "信噪比 < 8 分贝，或", "信噪比 < 10 且动态范围 < 18 分贝"],
         ["启动 NVIDIA RE-USE +", "TF-GridNetV3（各混 50% 原声）"]),
        ("第 4 档 · 极吵打架", "开齐全部 3 个！", C_RED, C_RED_PALE,
         ["触发条件：", "信噪比 < 5 分贝", "且第三级候选仍有分歧"],
         ["追加 Dream-GSR 修复（验音用）", "+ 开 158 MB Audio-GER 纠错"]),
    ]
    tw, tgap = (CONTENT_W - 0.66) / 4, 0.22
    for i, (tt, badge, fg, bg, cond_lines, action_lines) in enumerate(tiers):
        tx = MARGIN_X + i * (tw + tgap)
        add_rect(slide, tx, 4.22, tw, 2.18, fill=bg, border=fg, border_pt=0.95, rounded=True)
        add_rect(slide, tx, 4.22, tw, 0.36, fill=fg, border=None)
        add_textbox(slide, tx, 4.22, tw, 0.36, text=tt, font_size=8.4, bold=True, color=C_WHITE,
                    align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_pill(slide, tx + (tw - 1.38) / 2, 4.68, 1.38, 0.26, badge, fg=fg, bg=C_WHITE, border=fg, font_size=7.4)

        tb_c = add_textbox(slide, tx + 0.14, 5.02, tw - 0.28, 0.70, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        for j, cl in enumerate(cond_lines):
            add_rich_para(tb_c.text_frame, [(cl, 7.1, j == 0, C_BLACK if j == 0 else C_TEXT)],
                          first=(j == 0), align=PP_ALIGN.CENTER, line_spacing=1.18, space_after=1.5)

        add_rect(slide, tx + 0.14, 5.76, tw - 0.28, 0.50, fill=C_WHITE, border=fg, border_pt=0.55)
        tb_a = add_textbox(slide, tx + 0.18, 5.78, tw - 0.36, 0.46, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        for j, al in enumerate(action_lines):
            add_rich_para(tb_a.text_frame, [(al, 6.9, True, fg)], first=(j == 0),
                          align=PP_ALIGN.CENTER, line_spacing=1.16, space_after=1)
        if i < 3:
            add_arrow_right(slide, tx + tw + 0.03, 5.22, 0.16, 0.12, fg)


def build_slide_13_timuse_cooperation(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="拆解 TIMUSE（下）：多模型怎么严密配合？写字与验音彻底分离防乱编",
        tldr="第三级严格分两条通道：常规降噪负责给 5 路识别专家“写候选字”，TIMUSE 修复音频严禁写字，只和原声、降噪一起帮验音打分。",
        page_num=13,
        chapter_idx=1,
        takeaway="把“写字权”留给常规降噪、把“验音权”补给生成修复，既赚到极吵清晰音质红利，又零风险堵死乱编幻觉。",
    )

    add_rect(slide, MARGIN_X, 1.24, CONTENT_W, 1.98, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.85)
    add_rect(slide, MARGIN_X, 1.24, 0.34, 1.98, fill=C_NAVY, border=None)
    tb_la = add_textbox(slide, MARGIN_X, 1.24, 0.34, 1.98, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    for j, ch in enumerate(["通", "道", "一", "写", "字"]):
        add_rich_para(tb_la.text_frame, [(ch, 7.6, True, C_WHITE)], first=(j == 0), align=PP_ALIGN.CENTER, line_spacing=1.12, space_after=1)

    a_boxes = [
        ("输入视角（绝不含修复音）", ["原录音（16 kHz）", "NVIDIA RE-USE（混 50% 原声）", "TF-GridNetV3（混 50% 原声）"], C_NAVY, 2.50),
        ("5 路异构识别专家写草稿", ["aispeech-ASR-1206 · Whisper 加速版", "ishiki-asr-1.0 · Parakeet · IBM Granite", "多视角输出丰富的候选句子"], C_NAVY, 3.04),
        ("极吵外挂纠错（<5 分贝才开）", ["挂在主力上的 Audio-GER（158 MB）", "平时关闭不占额外底座显存", "字数护栏 [0.70, 1.40] 倍防乱吐"], C_AMBER_TXT, 2.66),
        ("产出候选文字池", ["只来自原声与常规降噪", "保证没有生成式修复的", "“脑补改词”幻觉！"], C_GREEN_TXT, 2.16),
    ]
    ax = MARGIN_X + 0.48
    for i, (bt, lines, col, bw) in enumerate(a_boxes):
        add_rect(slide, ax, 1.50, bw, 1.48, fill=C_WHITE, border=col, border_pt=0.95, rounded=True)
        add_rect(slide, ax, 1.50, bw, 0.32, fill=col, border=None)
        add_textbox(slide, ax, 1.50, bw, 0.32, text=bt, font_size=7.6, bold=True, color=C_WHITE,
                    align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        tb_a = add_textbox(slide, ax + 0.08, 1.88, bw - 0.16, 1.02, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        for j, ln in enumerate(lines):
            add_rich_para(tb_a.text_frame, [(ln, 7.2, j == 0 and i == 3, C_TEXT)], first=(j == 0),
                          align=PP_ALIGN.CENTER, line_spacing=1.24, space_after=2)
        if i < 3:
            add_arrow_right(slide, ax + bw + 0.07, 2.17, 0.22, 0.14, C_NAVY)
        ax += bw + 0.38

    add_rect(slide, MARGIN_X, 3.30, CONTENT_W, 0.26, fill=C_RED, border=None)
    add_textbox(slide, MARGIN_X, 3.30, CONTENT_W, 0.26,
                text="铁律隔离线：TIMUSE / Dream-GSR 生成的修复音频【绝对禁止】送进上面写候选字，只准进入下面通道当第三路验音参考！",
                font_size=7.6, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    add_rect(slide, MARGIN_X, 3.64, CONTENT_W, 1.72, fill=C_RED_PALE, border=C_RED_MID, border_pt=0.85)
    add_rect(slide, MARGIN_X, 3.64, 0.34, 1.72, fill=C_RED, border=None)
    tb_lb = add_textbox(slide, MARGIN_X, 3.64, 0.34, 1.72, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    for j, ch in enumerate(["通", "道", "二", "验", "音"]):
        add_rich_para(tb_lb.text_frame, [(ch, 7.6, True, C_WHITE)], first=(j == 0), align=PP_ALIGN.CENTER, line_spacing=1.12, space_after=1)

    b_boxes = [
        ("三路声音同时验音（极吵 <5 分贝）", ["0.35 × 原录音", "0.40 × NVIDIA RE-USE 降噪", "0.25 × Dream-GSR 修复（只验音）"], C_RED, 2.72),
        ("Fun-CosyVoice3 反向打分", ["把通道一的每条候选句子", "分别拿三路声音核对一遍", "算出最公平的三路平均违和度"], C_RED_DARK, 2.66),
        ("叠加三家正向打分", ["aispeech-ASR-1206（主力）", "IBM Granite + Whisper 加速版", "较吵权重 0.08/0.08/0.04 + 1.0 反向"], C_NAVY, 2.72),
        ("词级对齐投票出答案", ["逐词对齐所有候选的得分", "以最居中的候选当锚点投票", "输出最终最准识别文字"], C_NAVY, 2.26),
    ]
    bx = MARGIN_X + 0.48
    for i, (bt, lines, col, bw) in enumerate(b_boxes):
        add_rect(slide, bx, 3.84, bw, 1.32, fill=C_WHITE, border=col, border_pt=0.95, rounded=True)
        add_rect(slide, bx, 3.84, bw, 0.30, fill=col, border=None)
        add_textbox(slide, bx, 3.84, bw, 0.30, text=bt, font_size=7.4, bold=True, color=C_WHITE,
                    align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        tb_b = add_textbox(slide, bx + 0.08, 4.20, bw - 0.16, 0.90, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        for j, ln in enumerate(lines):
            add_rich_para(tb_b.text_frame, [(ln, 7.1, i == 0, C_RED_DARK if i == 0 else C_TEXT)], first=(j == 0),
                          align=PP_ALIGN.CENTER, line_spacing=1.22, space_after=1.5)
        if i < 3:
            add_arrow_right(slide, bx + bw + 0.07, 4.44, 0.22, 0.14, C_RED if i < 2 else C_NAVY)
        bx += bw + 0.38

    kpis = [
        ("6.26% → 6.24%", "强噪声 URGENT 2024", "错词 1,161 → 1,158（累计 −13.2%）", C_RED),
        ("净少错 7 个词", "大规模语音集 GigaSpeech", "26,400 / 397,143 · 零副作用", C_NAVY),
        ("零退步（6.03%）", "多人会议录音集 AMI", "错误数 4,968 稳稳守住无恶化", C_NAVY),
        ("0.00 秒额外耗时", "所有干净测试集", "未触发 <5 分贝门槛绝不开机", C_RED_DARK),
    ]
    kw = (CONTENT_W - 0.45) / 4
    for i, (val, lab, sub, col) in enumerate(kpis):
        kx = MARGIN_X + i * (kw + 0.15)
        add_rect(slide, kx, 5.52, kw, 0.92, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.75)
        add_rect(slide, kx, 5.52, kw, 0.05, fill=col, border=None)
        add_textbox(slide, kx + 0.10, 5.64, kw - 0.20, 0.28, text=val, font_size=12.6, bold=True, color=col, align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))
        add_textbox(slide, kx + 0.10, 5.95, kw - 0.20, 0.20, text=lab, font_size=7.9, bold=True, color=C_BLACK, align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))
        add_textbox(slide, kx + 0.10, 6.16, kw - 0.20, 0.20, text=sub, font_size=6.7, color=C_SUB, align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))


def build_slide_14_ablation(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="效果拆账：五步叠加让强噪声降错 13.2%，干净语音依然飞快",
        tldr="官方把五个功能一步步拆开算账，每一步都实打实降了错，同时靠四项工程优化做到免编译离线可跑。",
        page_num=14,
        chapter_idx=1,
        takeaway="贡献最大的一步是“降噪 + 反向听音校验”（单步少错 0.73 个百分点）；工程上免编译与零负担早退同样值得学习。",
    )

    add_image_fit(
        slide, FIG_DIR / "chart_ablation_progression.png",
        MARGIN_X, 1.24, 7.65, 5.14,
        pad=0.05, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="图：左为官方五步叠加降错曲线（每步都稳步变准）；右为不同场景的实时速度，干净演讲快到 149.8 倍，极吵场景主动慢下来精修（9.4 倍）。",
        caption_h=0.28, caption_size=7.0,
    )

    rx = MARGIN_X + 7.85
    rw = CONTENT_W - 7.85
    add_textbox(slide, rx, 1.24, rw, 0.24, text="五步拆账表：每多加一项技术到底少错多少？",
                font_size=8.8, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))

    ah = ["叠加步骤", "强噪声集", "公开 7 集", "这一步带来啥"]
    ar = [
        ["① 基础三级会诊", "7.19%", "4.21%", "多模型合作底座"],
        ["② +降噪与反向校验", "6.46%", "4.09%", "少 0.73 点（功臣最大）"],
        ["③ +双向四架构校验", "6.35%", "4.08%", "再少 0.11 个百分点"],
        ["④ +极吵外挂纠错", "6.26%", "4.07%", "再少 0.09 点（1161 错）"],
        ["⑤ +修复音频第三参考", "6.24%", "4.066%", "再少 0.02 点（额外少7词）"],
    ]
    tbl_sh = slide.shapes.add_table(len(ar) + 1, 4, Inches(rx), Inches(1.52), Inches(rw), Inches(2.04))
    tbl = tbl_sh.table
    for ci, w in enumerate([1.56, 0.78, 0.68, 1.503]):
        tbl.columns[ci].width = Inches(w)
    tbl.rows[0].height = Inches(0.32)
    for ci, h in enumerate(ah):
        style_table_cell(tbl.cell(0, ci), h, size=7.2, bold=True, color=C_WHITE, bg=C_NAVY,
                         align=PP_ALIGN.LEFT if ci in (0, 3) else PP_ALIGN.CENTER, border_hex="1F3A5F", pad_lr=0.03)
    for ri, row in enumerate(ar):
        tbl.rows[ri + 1].height = Inches(0.344)
        hi = (ri == 4)
        for ci, val in enumerate(row):
            style_table_cell(tbl.cell(ri + 1, ci), val, size=7.1, bold=(hi or ci == 1),
                             color=C_RED_DARK if hi else C_TEXT,
                             bg=C_RED_PALE if hi else (C_BG_LIGHT if ri % 2 == 1 else C_WHITE),
                             align=PP_ALIGN.LEFT if ci in (0, 3) else PP_ALIGN.CENTER, pad_lr=0.03)

    eng = [
        ("免编译跑通 RE-USE 加速核", "自己重写了轻量显卡加速代码，避开容易安装报错的第三方编译插件，完整无损加载 NVIDIA RE-USE 全部权重。"),
        ("Dream-GSR 独立轻量打包", "不依赖任何冷门外部包，只占 3.21 GB 显存，干净录音严格不启动、零额外等待。"),
        ("Audio-GER 外挂不抢底座显存", "158 MB 小模块直接挂在常驻主力模型身上，平时关闭、极吵才开，几乎不增显存压力。"),
        ("断网也能单进程复核", "官方验证过完全离线运行，并公开打包 11 个测试集的原始逐句结果清单供大家查账。"),
    ]
    add_textbox(slide, rx, 3.72, rw, 0.24, text="值得抄作业的 4 个实在工程细节",
                font_size=8.8, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    for i, (et, ed) in enumerate(eng):
        ey = 4.00 + i * 0.61
        add_rect(slide, rx, ey, rw, 0.54, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.7)
        add_rect(slide, rx, ey, 0.05, 0.54, fill=C_RED if i in (0, 1) else C_NAVY, border=None)
        tb = add_textbox(slide, rx + 0.13, ey + 0.04, rw - 0.22, 0.46, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_rich_para(tb.text_frame, [(f"{et}：", 7.4, True, C_BLACK), (ed, 7.2, False, C_TEXT)],
                      first=True, line_spacing=1.18, space_after=0)


def build_slide_15_takeaways(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="自研怎么学：拿走五条核心打法，坚决绕开四个落地大坑",
        tldr="把思必驰“挑数据、练听音、分难易、防幻觉、大教小”的精髓拿过来，但别直接搬 59 GB 英语重集成。",
        page_num=15,
        chapter_idx=2,
        takeaway="学思想而不照抄权重——最聪明的做法是用 20 亿级单模型扛在线业务，把重集成留给离线当“超级老师”生产好标注。",
    )

    lx, lw = MARGIN_X, 7.55
    add_rect(slide, lx, 1.24, lw, 5.18, fill=C_WHITE, border=C_BORDER, border_pt=0.8)
    add_rect(slide, lx, 1.24, lw, 0.36, fill=C_NAVY, border=None)
    add_textbox(slide, lx + 0.16, 1.24, lw - 0.32, 0.36, text="五条现在就能直接抄作业的自研打法",
                font_size=9.2, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    takes = [
        ("1", "先给数据做体检，别盲目堆时长（学 SURE-Tagger）",
         "先定一套覆盖噪声、口音、人数、停顿的标准化体检表，用小测试集找出模型到底怕什么，再针对性只补 1%–5% 最缺的录音。", C_NAVY),
        ("2", "把“听音验错”直接练进主力模型里（学轻量版训练）",
         "不要只靠上线后加后处理打补丁。训练我们基于 Qwen3-ASR 等 20 亿级自研主力模型时，把 READ 反向听音校验分当成强化学习奖励，上线零额外耗时更准。", C_RED),
        ("3", "在线服务学“简单句秒放行、难句请会诊”（学三级派单）",
         "绝不让所有用户请求都跑一遍重模型。八成以上清晰句子直接放行，只对吵闹或者前后拿不准的难句才触发降噪和多模型复核。", C_NAVY),
        ("4", "严守“降噪写字、修复只验音”铁律（学 TIMUSE / Dream-GSR）",
         "以后无论引入哪款生成式声音修复模型，都别让它直接输出最终文字；只把它当打分校验的参考音频，彻底杜绝好听却乱编字。", C_RED),
        ("5", "把大集成系统放在离线当“超级老师”（教导小模型）",
         "线上服务器扛不住近 59 GB 显存的大家伙，但完全可以放离线机房批量给海量无标注录音打高准度标签，反过来训练我们的轻量端侧小模型。", C_NAVY),
    ]
    for i, (num, t, d, col) in enumerate(takes):
        ty = 1.72 + i * 0.92
        add_rect(slide, lx + 0.16, ty, lw - 0.32, 0.82, fill=C_RED_PALE if col == C_RED else C_BG_LIGHT,
                 border=C_RED_MID if col == C_RED else C_BORDER, border_pt=0.72)
        add_badge(slide, lx + 0.28, ty + 0.27, num, size=0.27, bg=col, font_size=9.2)
        add_textbox(slide, lx + 0.66, ty + 0.09, lw - 0.96, 0.23, text=t, font_size=9.0, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, lx + 0.66, ty + 0.34, lw - 0.96, 0.42, text=d, font_size=7.6, color=C_TEXT, line_spacing=1.20, margin=(0, 0, 0, 0))

    rx = lx + lw + 0.24
    rw = CONTENT_W - lw - 0.24
    add_rect(slide, rx, 1.24, rw, 5.18, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.8)
    add_rect(slide, rx, 1.24, rw, 0.36, fill=C_RED, border=None)
    add_textbox(slide, rx + 0.16, 1.24, rw - 0.32, 0.36, text="四个千万别踩的落地大坑",
                font_size=9.2, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    redlines = [
        ("✕  语种大坑", "官方权重只测过英语",
         "如果我们要做中文、中英夹杂或方言，必须自己建中文体检标签，并换用支持中文的 CosyVoice 语音合成模型来做反向听音校验。"),
        ("✕  版权大坑", "含 NVIDIA RE-USE 非商用降噪器",
         "旗舰集成版里混入了非商用许可的 NVIDIA RE-USE 降噪模型，商用产品绝对不能直接照搬，必须换成自家或 Apache-2.0 开源降噪器。"),
        ("✕  功能大坑", "没有实时字幕与区分说话人",
         "这套系统只能离线处理短音频；做会议、车载或实时客服时，要设计成“前台边说边出字 + 后台异步精修一遍”的双层架构。"),
        ("✕  成本大坑", "显存太大、极吵场景变慢",
         "旗舰版峰值要吃掉 58.98 GB 显存，且吵闹场景速度掉到 9.4 倍；高并发线上业务应该以基于 Qwen3-ASR 等 20 亿级轻量单模型为主力，省钱又稳。"),
    ]
    for i, (tag, t, d) in enumerate(redlines):
        ry = 1.74 + i * 1.14
        add_rect(slide, rx + 0.16, ry, rw - 0.32, 1.00, fill=C_WHITE, border=C_RED_MID, border_pt=0.75)
        add_rect(slide, rx + 0.16, ry, 0.055, 1.00, fill=C_RED, border=None)
        add_pill(slide, rx + 0.30, ry + 0.11, 1.12, 0.22, tag, fg=C_RED_DARK, bg=C_RED_PALE, border=C_RED_MID, font_size=6.8)
        add_textbox(slide, rx + 1.50, ry + 0.10, rw - 1.76, 0.24, text=t, font_size=8.4, bold=True, color=C_BLACK, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_textbox(slide, rx + 0.30, ry + 0.40, rw - 0.56, 0.52, text=d, font_size=7.6, color=C_TEXT, line_spacing=1.22, margin=(0, 0, 0, 0))


def build_slide_16_roadmap(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="落地顺序：先用低成本两招快速见效，分三阶段建成自研飞轮",
        tldr="第一个月零风险先把“精准挑数据 + 反向听音洗脏标注”跑通，花钱最少、见效最快，再逐步升级大模型与蒸馏。",
        page_num=16,
        chapter_idx=2,
        takeaway="最务实的起步动作只有一件事：下周就用 1,000 条自家业务难例建一份“体检诊断集”，让后续每次迭代都能算清投入产出。",
    )

    add_image_fit(
        slide, FIG_DIR / "chart_self_asr_roi.png",
        MARGIN_X, 1.24, 6.45, 5.14,
        pad=0.05, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="图：把 6 个改进动作按“花销难度”和“提升效果”摆进四象限——左上红区最划算，右下灰色叉号不建议直接照搬。",
        caption_h=0.28, caption_size=7.0,
    )

    rx = MARGIN_X + 6.67
    rw = CONTENT_W - 6.67
    add_rect(slide, rx, 1.24, rw, 5.14, fill=C_WHITE, border=C_BORDER, border_pt=0.8)
    add_rect(slide, rx, 1.24, rw, 0.36, fill=C_NAVY, border=None)
    add_textbox(slide, rx + 0.16, 1.24, rw - 0.32, 0.36, text="未来半年三阶段行动清单（做什么 + 怎么算成功）",
                font_size=9.1, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    phases = [
        ("第一阶段 · 0 到 1 个月", "先做数据体检与洗脏标注（最划算）", C_RED, [
            "做出什么：一套支持自家语种的轻量化录音贴标签工具（借鉴 SURE-Tagger），加上基于 CosyVoice 的反向听音洗脏标注脚本。",
            "怎么动手：排查线上最容易错的录音类型，踢掉明显标错的训练数据，按 1% 到 5% 的比例精准补数。",
            "验收标准：建好 1,000 条黄金诊断集，首轮微调让最难子集词错误率相对下降至少 10%。",
        ]),
        ("第二阶段 · 1 到 3 个月", "训练主力模型听音奖励 + 分级派单", C_NAVY, [
            "做出什么：带反向听音奖励练出来的主力轻量单模型，以及“简单句快放行、吵闹句细会诊”的服务框架。",
            "怎么动手：换成 Apache-2.0 可免费商用的降噪器；特别吵的场景试点接入生成修复只做验音参考，严禁直接出字。",
            "验收标准：线上平均等待时间增加不超过 15%，吵闹和远场业务词错误率相对下降至少 15%，且无版权隐患。",
        ]),
        ("第三阶段 · 3 到 6 个月", "搭离线超级老师 + 实时流式飞轮", C_NAVY, [
            "做出什么：离线大集成自动打标集群，搭配前台实时出字、后台异步精修的完整产品方案。",
            "怎么动手：不断把线上真实难例交给离线大老师批出近乎真值的答案，定期反过来教导端侧轻量小模型。",
            "验收标准：跑通“线上回流 → 体检找短板 → 大老师打标 → 小模型升级”的自动循环。",
        ]),
    ]
    for i, (tag, ptitle, col, bullets) in enumerate(phases):
        py = 1.72 + i * 1.52
        add_rect(slide, rx + 0.16, py, rw - 0.32, 1.38, fill=C_RED_PALE if i == 0 else C_BG_LIGHT,
                 border=C_RED_MID if i == 0 else C_BORDER, border_pt=0.8)
        add_rect(slide, rx + 0.16, py, 0.06, 1.38, fill=col, border=None)
        add_pill(slide, rx + 0.30, py + 0.12, 1.56, 0.22, tag, fg=C_WHITE, bg=col, border=col, font_size=6.8)
        add_textbox(slide, rx + 1.96, py + 0.10, rw - 2.22, 0.26, text=ptitle, font_size=9.1, bold=True,
                    color=C_BLACK, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        tb = add_textbox(slide, rx + 0.30, py + 0.40, rw - 0.58, 0.90, margin=(0, 0, 0, 0))
        for j, b in enumerate(bullets):
            lead, rest = b.split("：", 1)
            add_rich_para(tb.text_frame, [(f"▸ {lead}：", 7.5, True, col), (rest, 7.4, False, C_TEXT)],
                          first=(j == 0), line_spacing=1.20, space_after=3.5)


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def main() -> None:
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    builders = [
        build_slide_01_cover,
        build_slide_02_overview,
        build_slide_03_basics_language,
        build_slide_04_architecture,
        build_slide_05_leaderboard,
        build_slide_06_challenges_map,
        build_slide_07_sure_pipeline,
        build_slide_08_sure_selection,
        build_slide_09_read_paper,
        build_slide_10_read_aispeech,
        build_slide_11_timuse_paper_scope,
        build_slide_12_timuse_noise_routing,
        build_slide_13_timuse_cooperation,
        build_slide_14_ablation,
        build_slide_15_takeaways,
        build_slide_16_roadmap,
    ]
    for fn in builders:
        fn(prs)

    prs.save(str(OUT_PPTX))
    print(f"[OK] Built {OUT_PPTX} ({len(prs.slides)} slides, {OUT_PPTX.stat().st_size//1024} KB)")


if __name__ == "__main__":
    main()
