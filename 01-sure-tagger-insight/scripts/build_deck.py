#!/usr/bin/env python3
"""Build a 12-slide plain-Chinese Huawei-style PPTX for SURE-Tagger Paper Insight.

Principles:
  - Plain, approachable Chinese explanations (no cryptic abbreviations/jargon)
  - Keep proper nouns (model/paper/dataset names) in natural English
  - Top navy '一眼看懂｜' banner + bottom red '本页总结｜' bar on EVERY content slide
  - Cover slide includes '这篇论文讲什么（一眼看懂）' summary box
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

BASE_DIR = Path(__file__).resolve().parent.parent
FIG_DIR = BASE_DIR / "research" / "figures"
OUT_PPTX = BASE_DIR / "SURE-Tagger_论文深度洞察.pptx"

# Huawei Editorial Palette (汇报版)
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
CONTENT_W = 13.333 - 2 * MARGIN_X
TOTAL_SLIDES = 12
FOOTER_DEFAULT = "数据来源：SURE-Tagger 论文（上海交通大学 X-LANCE 实验室 & 思必驰，2026 年，arXiv:2610.32198）"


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


def set_cell_margins(cell, l: float = 0.055, r: float = 0.055, t: float = 0.025, b: float = 0.025) -> None:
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
                  caption_h: float = 0.26,
                  caption_size: float = 7.0):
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
    labels = ["痛点与思路", "原理怎么用", "效果与落地"]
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
    bg = slide.background
    bg.fill.solid()
    bg.fill.fore_color.rgb = C_WHITE

    add_rect(slide, 0, 0, 13.333, 0.045, fill=C_RED, border=None)

    title_w = CONTENT_W - (3.08 if chapter_idx is not None else 0.0)
    add_textbox(
        slide, MARGIN_X, 0.17, title_w, 0.42,
        text=title, font_size=14.1, bold=True, color=C_BLACK,
        align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.05,
        margin=(0.0, 0.02, 0.0, 0.0)
    )
    if chapter_idx is not None:
        add_chapter_nav(slide, chapter_idx)

    sy, sh = 0.65, 0.42
    add_rect(slide, MARGIN_X, sy, CONTENT_W, sh, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.75)
    add_rect(slide, MARGIN_X, sy, 0.065, sh, fill=C_NAVY, border=None)
    tb_top = add_textbox(slide, MARGIN_X + 0.16, sy, CONTENT_W - 0.26, sh,
                         valign=MSO_ANCHOR.MIDDLE, margin=(0, 0.02, 0, 0))
    add_rich_para(
        tb_top.text_frame,
        [("一眼看懂｜", 9.6, True, C_NAVY), (tldr, 9.4, False, C_BLACK)],
        first=True, line_spacing=1.10, space_after=0
    )

    vy, vh = 6.60, 0.48
    add_rect(slide, MARGIN_X, vy, CONTENT_W, vh, fill=C_RED_PALE, border=C_RED_MID, border_pt=0.75)
    add_rect(slide, MARGIN_X, vy, 0.065, vh, fill=C_RED, border=None)
    tb_bot = add_textbox(slide, MARGIN_X + 0.17, vy, CONTENT_W - 0.26, vh,
                         valign=MSO_ANCHOR.MIDDLE, margin=(0, 0.02, 0, 0))
    add_rich_para(
        tb_bot.text_frame,
        [("本页总结｜", 9.6, True, C_RED), (takeaway, 9.2, False, C_BLACK)],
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


def style_table_cell(cell, text: str, size: float = 7.8, bold: bool = False,
                     color: RGBColor = C_TEXT, bg: Optional[RGBColor] = None,
                     align: PP_ALIGN = PP_ALIGN.CENTER, font_name: str = FONT_CN,
                     border_hex: str = "D9D9D9", pad_lr: float = 0.045, pad_tb: float = 0.022) -> None:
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
# Slide Builders (1–12, Plain Chinese + English Proper Nouns, Zero Notes)
# ---------------------------------------------------------------------------
def build_slide_01_cover(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = C_WHITE

    add_rect(slide, 0, 0, 13.333, 0.08, fill=C_RED, border=None)

    add_textbox(slide, 0.72, 0.90, 6.4, 0.30,
                text="语音论文通俗洞察 · 大白话精简版（arXiv:2610.32198）",
                font_size=10.3, bold=True, color=C_RED, margin=(0, 0, 0, 0))

    tb = add_textbox(slide, 0.72, 1.30, 6.45, 1.66, margin=(0, 0, 0, 0))
    add_rich_para(tb.text_frame, [("SURE-Tagger 论文深度洞察", 29.0, True, C_BLACK)],
                  first=True, line_spacing=1.14, space_after=6)
    add_rich_para(tb.text_frame, [("给录音开一张“五维体检单”\n精准找短板、1 小时挑数降错 14.3%", 19.2, True, C_BLACK)],
                  line_spacing=1.32, space_after=0)

    add_rect(slide, 0.72, 3.04, 1.70, 0.055, fill=C_RED, border=None)

    add_rect(slide, 0.72, 3.28, 6.32, 1.48, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.85)
    add_rect(slide, 0.72, 3.28, 0.075, 1.48, fill=C_NAVY, border=None)
    add_textbox(slide, 0.94, 3.38, 5.8, 0.24, text="这篇论文讲什么（一眼看懂）",
                font_size=9.6, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    add_textbox(slide, 0.94, 3.66, 5.90, 0.98,
                text="以前给录音贴标签全靠模型“自由写一句话”，漏写了什么根本查不出来，也搞不清模型到底怕哪类录音。SURE-Tagger 给每条录音开一张固定格式的“五维体检单”，看不清就老实写“不确定”，既能把主流语音识别模型的短板扒得清清楚楚，又能在只花 1 小时训练预算时精准挑出最补短板的好数据。",
                font_size=8.9, color=C_TEXT, line_spacing=1.32, margin=(0, 0, 0, 0))

    cards = [
        ("五维标准化体检单", "19 项固定字段 + 10 项补充描述"),
        ("找错因强 15.8 倍", "一眼定位短促又吵闹的崩溃死角"),
        ("1 小时降错 14.3%", "Qwen3-ASR-1.7B 实测稳健提分"),
    ]
    cw, gap = 2.02, 0.13
    for i, (k, v) in enumerate(cards):
        cx = 0.72 + i * (cw + gap)
        add_rect(slide, cx, 5.04, cw, 0.86, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.75)
        add_rect(slide, cx, 5.04, cw, 0.05, fill=C_RED if i == 2 else C_NAVY, border=None)
        add_textbox(slide, cx + 0.10, 5.20, cw - 0.20, 0.30, text=k, font_size=10.3, bold=True,
                    color=C_RED_DARK if i == 2 else C_NAVY, margin=(0, 0, 0, 0))
        add_textbox(slide, cx + 0.10, 5.54, cw - 0.20, 0.24, text=v, font_size=7.2, color=C_SUB, margin=(0, 0, 0, 0))

    add_image_fit(slide, FIG_DIR / "gen_cover_visual.png", 7.35, 1.15, 5.45, 4.75,
                  pad=0.06, frame_border=C_BORDER, frame_fill=C_WHITE)

    add_rect(slide, 0.72, 6.72, 11.89, 0.015, fill=C_BORDER, border=None)
    add_textbox(slide, 0.72, 6.84, 9.6, 0.28,
                text="汇报版 · 原生可编辑 · 共 12 页 · 无演讲稿（上海交通大学 X-LANCE 实验室 & 思必驰 · 通俗中文讲解）",
                font_size=8.0, color=C_MUTED, margin=(0, 0, 0, 0))
    add_textbox(slide, 11.0, 6.84, 1.61, 0.28, text="2026 年 12 月",
                font_size=8.0, color=C_MUTED, align=PP_ALIGN.RIGHT, margin=(0, 0, 0, 0))


def build_slide_02_overview(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="全篇导读：三步看懂怎么给录音开一张“五维体检单”",
        tldr="只讲三件事：传统描述为什么不行、SURE-Tagger 怎么做体检表、效果有多强以及我们怎么落地。",
        page_num=2,
        takeaway="好数据比多数据更管用——把模糊的“一句话录音描述”变成可检索的体检表，语音模型迭代才能指哪打哪。",
    )

    add_rect(slide, MARGIN_X, 1.24, CONTENT_W, 1.08, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.8)
    add_rect(slide, MARGIN_X, 1.24, 0.075, 1.08, fill=C_RED, border=None)
    add_textbox(slide, MARGIN_X + 0.22, 1.34, 2.6, 0.24, text="用一句话讲完这篇论文",
                font_size=9.5, bold=True, color=C_RED_DARK, margin=(0, 0, 0, 0))
    tb = add_textbox(slide, MARGIN_X + 0.22, 1.62, CONTENT_W - 0.44, 0.60, margin=(0, 0, 0, 0))
    add_rich_para(tb.text_frame, [
        ("SURE-Tagger 不再让大模型自由乱写录音描述，而是先请几个", 11.0, False, C_TEXT),
        ("轻量小专家各自查证", 11.0, True, C_NAVY),
        ("（谁说话、说了啥、背景吵不吵），再汇总填进一张", 11.0, False, C_TEXT),
        ("五维标准化体检表", 11.0, True, C_RED),
        ("（看不清就填“不确定”），最后靠这张表精准揪出模型短板并", 11.0, False, C_TEXT),
        ("定向挑出最补短板的 1 小时好数据", 11.0, True, C_NAVY),
        ("。", 11.0, False, C_TEXT),
    ], first=True, line_spacing=1.30, space_after=0)

    chapters = [
        ("01", "痛点与思路", "第 3–4 页", C_NAVY, [
            "自由描述漏说不代表没有，根本没法横比",
            "整库平均分藏住了“又短又吵”的崩溃角落",
            "只花 1 小时乱挑数据，强模型反而越练越差",
            "对比五类路线，看清第三条路线的独特价值",
        ]),
        ("02", "原理怎么用", "第 5–7 页", C_RED, [
            "五维体检表：确定有 / 确定无 / 看不清不确定",
            "轻量小专家先查证，DeepSeek-V4-Pro 一次拍板",
            "建 1,150 条双源考场 Tag-Bench 防照抄提示词",
            "设三档防蒙猜计分规则，确保评估公平可信",
        ]),
        ("03", "效果与落地", "第 8–12 页", C_NAVY, [
            "真实 25/29 项、合成 24/29 项全面第一",
            "聚出 6 类声音环境，扒出 7 款模型隐蔽死角",
            "1 小时挑数让 Qwen3-ASR-1.7B 降错 14.3%",
            "排除“交白卷刷分”并给出三阶段落地飞轮",
        ]),
    ]
    cw, gap = (CONTENT_W - 0.36) / 3, 0.18
    for i, (num, cname, pages, acc, items) in enumerate(chapters):
        cx = MARGIN_X + i * (cw + gap)
        add_rect(slide, cx, 2.56, cw, 2.40, fill=C_WHITE, border=C_BORDER, border_pt=0.8)
        add_rect(slide, cx, 2.56, cw, 0.06, fill=acc, border=None)
        add_textbox(slide, cx + 0.18, 2.76, 0.56, 0.38, text=num, font_size=20.0, bold=True, color=acc, margin=(0, 0, 0, 0))
        add_textbox(slide, cx + 0.72, 2.80, 2.1, 0.32, text=cname, font_size=13.4, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_pill(slide, cx + cw - 0.98, 2.82, 0.82, 0.26, pages, fg=acc,
                 bg=C_RED_PALE if acc == C_RED else C_NAVY_PALE,
                 border=C_RED_MID if acc == C_RED else C_NAVY_BORDER, font_size=7.4)
        add_rect(slide, cx + 0.18, 3.26, cw - 0.36, 0.012, fill=C_BORDER, border=None)
        tb = add_textbox(slide, cx + 0.18, 3.42, cw - 0.36, 1.38, margin=(0, 0, 0, 0))
        for j, it in enumerate(items):
            add_rich_para(tb.text_frame, [("▪  ", 8.9, True, acc), (it, 8.9, False, C_TEXT)],
                          first=(j == 0), line_spacing=1.26, space_after=6)

    kpis = [
        ("25 / 29 项", "真实录音榜拿第一", "综合得分 76.28% 远超对手", C_RED),
        ("79.5%", "人工盲评偏爱比例", "200 条独立对比赢下 159 条", C_NAVY),
        ("15.8 倍", "定位错因解释力", "0.348 对比自由描述 0.022", C_RED),
        ("少错 14.3%", "1 小时预算挑数微调", "Qwen3-ASR-1.7B 从 5.50% 降到 4.71%", C_NAVY),
    ]
    kw = (CONTENT_W - 0.45) / 4
    for i, (val, lab, sub, col) in enumerate(kpis):
        kx = MARGIN_X + i * (kw + 0.15)
        add_rect(slide, kx, 5.22, kw, 1.14, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.75)
        add_textbox(slide, kx + 0.14, 5.34, kw - 0.28, 0.36, text=val, font_size=15.4, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, kx + 0.14, 5.75, kw - 0.28, 0.24, text=lab, font_size=8.6, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, kx + 0.14, 6.02, kw - 0.28, 0.24, text=sub, font_size=7.4, color=C_SUB, margin=(0, 0, 0, 0))


def build_slide_03_motivation(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="传统痛点：自由一句话描述和整库平均分，为什么总帮倒忙？",
        tldr="自由描述漏说不代表没有，整库平均分藏住了严重崩溃，导致小预算微调常常抓错药、越练越差。",
        page_num=3,
        chapter_idx=0,
        takeaway="只要底层还是模糊的自然语言描述和笼统平均分，我们就永远搞不清模型到底怕哪种声音。",
    )

    lx, lw = MARGIN_X, 6.62
    add_image_fit(
        slide, FIG_DIR / "fig1_motivation.png",
        lx, 1.24, lw, 3.82,
        pad=0.06, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="论文原图大白话解读：左边自由描述漏提“混响/背景乐”，分不清到底是没有还是忘了说；右边 SURE-Tagger 体检表把每项查得清清楚楚。",
        caption_h=0.30, caption_size=7.0,
    )

    # 3 plain evidence stats
    stats = [
        ("78.3%", "自由描述拒答率", "Qwen-Omni-Captioner 真实录音大半项没交代", C_NAVY),
        ("5.1% → 86.4%", "同个模型天差地别", "Qwen3-ASR-1.7B 遇极短稀疏语音直接崩溃", C_RED),
        ("+12.3%~+24.4%", "乱挑数据反致变差", "同样 1 小时微调，随机和自由描述都帮倒忙", C_RED_DARK),
    ]
    sw = (lw - 0.28) / 3
    for i, (val, lab, sub, col) in enumerate(stats):
        sx = lx + i * (sw + 0.14)
        add_rect(slide, sx, 5.20, sw, 1.20, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.75)
        add_rect(slide, sx, 5.20, sw, 0.05, fill=col, border=None)
        add_textbox(slide, sx + 0.10, 5.34, sw - 0.20, 0.30, text=val, font_size=11.6, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, sx + 0.10, 5.69, sw - 0.20, 0.22, text=lab, font_size=8.0, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, sx + 0.10, 5.94, sw - 0.20, 0.38, text=sub, font_size=6.8, color=C_SUB, line_spacing=1.18, margin=(0, 0, 0, 0))

    rx = lx + lw + 0.24
    rw = CONTENT_W - lw - 0.24
    challenges = [
        ("1", "漏洞一：漏说了，不等于真没有", C_NAVY,
         "让模型自由写一句话介绍录音，如果没提到“有背景音乐”或“有回声”，可能是真没有，也可能只是模型漏看忘了说。拿这种模糊文本做批量筛选，查出来的数据肯定错漏百出。"),
        ("2", "漏洞二：平均分掩盖了“致命死角”", C_RED,
         "一个测试集里既有安静棚录，也有吵闹街头。只看整体平均词错率，根本发现不了多条件撞一起时的灾难——例如英语录音只要“短于 3 秒 + 空白杂音多”，错误率会暴涨到 83.8%。"),
        ("3", "漏洞三：1 小时预算乱挑，越练越笨", C_NAVY,
         "现在的语音识别大模型已经很强了（基础错误率仅 5.50%）。如果只给 1 小时微调预算却随机抓数据，或者靠自由描述挑数据，反而会把原本学稳的能力冲坏，错率涨到 6.17%～6.83%。"),
    ]
    for i, (num, title, col, desc) in enumerate(challenges):
        cy = 1.24 + i * 1.78
        add_rect(slide, rx, cy, rw, 1.62, fill=C_RED_PALE if col == C_RED else C_WHITE,
                 border=C_RED_MID if col == C_RED else C_BORDER, border_pt=0.8)
        add_rect(slide, rx, cy, 0.06, 1.62, fill=col, border=None)
        add_badge(slide, rx + 0.18, cy + 0.20, num, size=0.28, bg=col, font_size=9.2)
        add_textbox(slide, rx + 0.56, cy + 0.19, rw - 0.72, 0.28, text=title, font_size=10.2, bold=True, color=col, margin=(0, 0, 0, 0))
        add_rect(slide, rx + 0.18, cy + 0.56, rw - 0.34, 0.012, fill=C_BORDER, border=None)
        add_textbox(slide, rx + 0.18, cy + 0.68, rw - 0.34, 0.84, text=desc, font_size=8.2, color=C_TEXT, line_spacing=1.28, margin=(0, 0, 0, 0))


def build_slide_04_comparison(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="路线对比：补齐“查得准、找得准病根、挑得出好数据”断层",
        tldr="它没有盲目去训练一个更大的全能语音大模型，而是把“感知取证”和“逻辑填表”拆开来做，走出第三条路。",
        page_num=4,
        chapter_idx=0,
        takeaway="真正拉开差距的不是参数有多大，而是用三态标准化体检表把模糊音频变成能精准计算的数据资产。",
    )

    headers = ["路线 / 代表工具", "长什么样", "会不会区分“不确定”", "能不能多条件筛选", "挑数据补短板效果", "核心特点与局限"]
    rows = [
        ["自由描述模型\nQwen-Omni-Captioner", "写一段自然语言\n介绍录音", "不会（漏提就瞎猜\n拒答率 78.3%）", "很难（靠文字搜索\n经常漏找误找）", "差（1 小时微调\n错率涨 24.4%）", "读着顺眼，但没法当\n严谨的数据体检表"],
        ["通用多模态大模型\nQwen3-Omni-Flash", "直接问它音频\n各种属性", "较弱（真实录音\n拒答率 29.8%）", "一般（格式有时\n不整齐难批量查）", "不稳定", "大模型通才什么都能聊，\n但数人数、卡时长不准"],
        ["静态固定标签工具\n传统音频事件库", "打几个固定标签\n（笑声/音乐）", "只有有/没有\n二选一", "只能筛单个简单标签\n不能组合查", "无法针对识别模型\n短板挑数", "管得了声音类别，\n管不了说话节奏和文字"],
        ["纯打分评测榜\n常规词错率统计", "跑完测试给一个\n总平均分", "不涉及属性标注", "只能按数据集名字\n粗略切分", "不能指导精准\n挑训练数据", "只知道考得不好，\n不知道错在哪类录音"],
        ["SURE-Tagger\n（本论文路线）", "五维体检表 +\n一段补充描述", "会！（确定有/无/\n不确定三态分明）", "完全可以（按多条件\n像查表格一样精准）", "强！（1 小时微调\n稳降 14.3%）", "轻量小专家先查证，\n再一次汇总成标准表格"],
    ]
    tbl_sh = slide.shapes.add_table(len(rows) + 1, 6, Inches(MARGIN_X), Inches(1.24), Inches(CONTENT_W), Inches(3.26))
    tbl = tbl_sh.table
    for ci, cw in enumerate([2.10, 1.85, 1.85, 2.00, 1.82, 2.753]):
        tbl.columns[ci].width = Inches(cw)
    tbl.rows[0].height = Inches(0.40)
    for ci, h in enumerate(headers):
        style_table_cell(tbl.cell(0, ci), h, size=8.1, bold=True, color=C_WHITE, bg=C_NAVY,
                         align=PP_ALIGN.LEFT, border_hex="1F3A5F", pad_lr=0.05)
    for ri, rdata in enumerate(rows):
        tbl.rows[ri + 1].height = Inches(0.572)
        is_ours = (ri == 4)
        for ci, val in enumerate(rdata):
            style_table_cell(
                tbl.cell(ri + 1, ci), val, size=7.5,
                bold=(ci == 0) or (is_ours and ci in (2, 4)),
                color=C_RED_DARK if (is_ours and ci in (0, 2, 4)) else (C_NAVY if ci == 0 else C_TEXT),
                bg=C_RED_PALE if is_ours else (C_BG_LIGHT if ri % 2 == 1 else C_WHITE),
                align=PP_ALIGN.LEFT, border_hex="F6C8CA" if is_ours else "D9D9D9", pad_lr=0.05
            )

    # Bottom 3 paradigm shift cards
    shifts = [
        ("从“凭感觉描述”到“按表格体检”", "把模糊话术变成五维固定字段，强制区分“确定没有”和“没把握不确定”，从此每条录音都能横向比较。", C_NAVY),
        ("从“单挑通才”到“专家查证 + 拍板”", "数几个人说话、听语种、查噪音让轻量小专家干（只激活 19.5–31.1 亿参数），逻辑整合交给大模型一次搞定。", C_RED),
        ("从“盲目堆时长”到“精准补短板”", "同一张体检表既能诊断模型怕哪种声音，又能回候选池里精准抓出同类录音去补课，打通评测与训练。", C_NAVY),
    ]
    sw = (CONTENT_W - 0.36) / 3
    for i, (t, d, col) in enumerate(shifts):
        sx = MARGIN_X + i * (sw + 0.18)
        add_rect(slide, sx, 4.74, sw, 1.62, fill=C_RED_PALE if col == C_RED else C_BG_LIGHT,
                 border=C_RED_MID if col == C_RED else C_BORDER, border_pt=0.8)
        add_rect(slide, sx, 4.74, sw, 0.055, fill=col, border=None)
        add_textbox(slide, sx + 0.16, 4.92, sw - 0.32, 0.28, text=t, font_size=9.8, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, sx + 0.16, 5.26, sw - 0.32, 0.92, text=d, font_size=8.2, color=C_TEXT, line_spacing=1.28, margin=(0, 0, 0, 0))


def build_slide_05_schema(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="妙招一 · 五维体检表：把录音拆成必查项，看不清就填“不确定”",
        tldr="把一条录音拆成 5 类固定检查项和 1 段补充说明，每一格只能填“确定有 / 确定没有 / 不确定”，绝不瞎猜。",
        page_num=5,
        chapter_idx=1,
        takeaway="把“确定没有”和“没法判断”彻底拆开，是后面按多个条件组合筛选录音而不冤枉好样本的关键。",
    )

    lx, lw = MARGIN_X, 6.75
    add_textbox(slide, lx, 1.24, lw, 0.24, text="五维标准化体检表 + 补充描述（共 29 个正式评测项）",
                font_size=9.2, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
    layers = [
        ("第一维\n词汇内容", "6 项", "识别文字、语种、词数、有没有重复、重复次数、口头禅占比", C_NAVY),
        ("第二维\n说话人", "5 项", "一共几个人、有没有人声、是不是多人、有没有抢话重叠、男女分布", C_NAVY),
        ("第三维\n停顿节奏", "4 项", "换了几次人说话、有没有轮换、重叠时长占比、每分钟切换频率", C_NAVY),
        ("第四维\n副语言", "预留", "情绪、笑声、口音、语调快慢（表里已留空位，本版暂未打分）", C_MUTED),
        ("第五维\n背景声音", "4 项", "静音与非人声占比、语音/音乐事件、有没有背景乐、外部噪声类型", C_RED),
        ("补充描述\n自由说明", "10 项", "整体场景摘要、清晰度、氛围短语、主体内容等开放式文字补充", C_NAVY),
    ]
    for i, (lt, cnt, desc, col) in enumerate(layers):
        ly = 1.54 + i * 0.68
        add_rect(slide, lx, ly, lw, 0.60, fill=C_RED_PALE if col == C_RED else (C_BG_GRAY if col == C_MUTED else C_WHITE),
                 border=C_RED_MID if col == C_RED else C_BORDER, border_pt=0.75)
        add_rect(slide, lx, ly, 1.18, 0.60, fill=col, border=None)
        add_textbox(slide, lx, ly, 1.18, 0.60, text=lt, font_size=7.9, bold=True, color=C_WHITE,
                    align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.15, margin=(0, 0, 0, 0))
        add_pill(slide, lx + 1.32, ly + 0.17, 0.62, 0.26, cnt, fg=col,
                 bg=C_WHITE, border=col, font_size=7.2)
        add_textbox(slide, lx + 2.08, ly + 0.04, lw - 2.22, 0.52, text=desc, font_size=7.8,
                    color=C_TEXT, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.20, margin=(0, 0, 0, 0))

    add_rect(slide, lx, 5.68, lw, 0.72, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.75)
    add_textbox(slide, lx + 0.16, 5.74, lw - 0.32, 0.60,
                text="核心查法（多条件组合筛选）：想找“英语 + 多人说话 + 有人抢话 + 背景有音乐”的录音？直接像在 Excel 里勾筛选项一样精准捞出；标注为“不确定”的录音绝不会混进“确定没有”的那一组。",
                font_size=7.9, color=C_NAVY, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.25, margin=(0, 0, 0, 0))

    rx = lx + lw + 0.24
    rw = CONTENT_W - lw - 0.24
    rules = [
        ("规则 1：三态分明，不逼模型瞎猜", C_RED,
         "每一项只有三种填法：① 确定有（填具体值）；② 确定没有（填“无”或“否”）；③ 证据不足看不清（老老实实填“不确定”）。杜绝把没听清的东西误写成“没有”。"),
        ("规则 2：既能精确查表格，又能读故事", C_NAVY,
         "前五维是整齐的开关和数字，方便电脑毫秒级批量查询和画误差热力图；第六块保留自由文字补充，确保不丢掉整体场景氛围。"),
    ]
    ry = 1.24
    for t, col, d in rules:
        add_rect(slide, rx, ry, rw, 1.32, fill=C_RED_PALE if col == C_RED else C_WHITE,
                 border=C_RED_MID if col == C_RED else C_BORDER, border_pt=0.8)
        add_rect(slide, rx, ry, 0.06, 1.32, fill=col, border=None)
        add_textbox(slide, rx + 0.16, ry + 0.12, rw - 0.30, 0.26, text=t, font_size=9.5, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, rx + 0.16, ry + 0.44, rw - 0.30, 0.78, text=d, font_size=8.0, color=C_TEXT, line_spacing=1.28, margin=(0, 0, 0, 0))
        ry += 1.44

    # Plain-Chinese sample card (looks like a real filled checkup slip)
    add_rect(slide, rx, 4.16, rw, 2.24, fill=C_BG_LIGHT, border=C_BORDER_STRONG, border_pt=0.8)
    add_rect(slide, rx, 4.16, rw, 0.34, fill=C_NAVY, border=None)
    add_textbox(slide, rx + 0.16, 4.16, rw - 0.32, 0.34, text="真实体检单长什么样？（通俗示例）",
                font_size=8.6, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    kv = [
        ("语种", "英语（已由文字与音频交叉确认）"),
        ("说话人数", "2 人（确定有抢话重叠，重叠占 15%）"),
        ("背景音乐", "确定有"),
        ("房间回声", "不确定（证据不足，不瞎填“无”！）"),
        ("补充说明", "两位说话人在轻微背景乐下轻松对话，语速偏快"),
    ]
    tb = add_textbox(slide, rx + 0.18, 4.62, rw - 0.34, 1.66, margin=(0, 0, 0, 0))
    for j, (k, v) in enumerate(kv):
        col = C_RED_DARK if "不确定" in v else C_NAVY
        add_rich_para(tb.text_frame, [(f"{k}：", 8.1, True, col), (v, 8.0, False, C_TEXT)],
                      first=(j == 0), line_spacing=1.24, space_after=5.5)


def build_slide_06_pipeline(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="妙招二 · 专家查证再拍板：小工具各司其职，大模型一次汇总",
        tldr="数人数、听语种、查噪音交给轻量小专家，再把原始证据统一交 DeepSeek-V4-Pro 一次填好体检表。",
        page_num=6,
        chapter_idx=1,
        takeaway="小专家干精确感知、大模型干逻辑汇总裁决——又准、又省算力、还不爱瞎编。",
    )

    lx, lw = MARGIN_X, 6.72
    add_image_fit(
        slide, FIG_DIR / "fig2_schema_state.png",
        lx, 1.24, lw, 3.86,
        pad=0.06, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="论文原图大白话解读：左边几个专门小工具先听出“语种、几个人、背景声、转写草稿”，中间核对冲突后汇总成表，右边即可跨库查模型短板。",
        caption_h=0.30, caption_size=7.0,
    )

    kpis = [
        ("39.1 亿", "全部小专家总大小", "体量很轻，不占大集群", C_NAVY),
        ("19.5–31.1 亿", "每条录音实际启动", "按语种动态调用省算力", C_NAVY),
        ("只调 1 次", "大模型汇总拍板", "DeepSeek-V4-Pro 单次填表", C_RED),
        ("+9.72 个点", "语种准确率飙升", "88.90% → 98.62%", C_RED_DARK),
    ]
    kw = (lw - 0.30) / 4
    for i, (v, l, s, c) in enumerate(kpis):
        kx = lx + i * (kw + 0.10)
        add_rect(slide, kx, 5.26, kw, 1.14, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.75)
        add_textbox(slide, kx + 0.08, 5.38, kw - 0.16, 0.32, text=v, font_size=11.0, bold=True, color=c, align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))
        add_textbox(slide, kx + 0.08, 5.74, kw - 0.16, 0.22, text=l, font_size=7.6, bold=True, color=C_BLACK, align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))
        add_textbox(slide, kx + 0.08, 5.99, kw - 0.16, 0.32, text=s, font_size=6.6, color=C_SUB, align=PP_ALIGN.CENTER, line_spacing=1.15, margin=(0, 0, 0, 0))

    rx = lx + lw + 0.24
    rw = CONTENT_W - lw - 0.24
    steps = [
        ("第一步 · 按需派轻量小专家取证", C_NAVY, [
            "先用 FireRedLID 快速判断是什么语言；",
            "中文或英文派给 MOSS-Diarize 分说话人，其他语种派给 DiariZen；",
            "再用 FireRedAED 听背景音乐和噪音，加上识别模型输出文字草稿。",
        ]),
        ("第二步 · 发现证据打架就自动核对", C_RED, [
            "如果转写出来的文字里超过 90% 是同一种语言，却和语种判断器冲突：",
            "同属一个分人工具组的，自动按文字修正语种；跨组大冲突则老实标“不确定”，并把原始证据留底方便人查。",
        ]),
        ("第三步 · 大模型一次汇总，不瞎编", C_NAVY, [
            "把所有小工具的原始发现和冲突记录，连同体检表格式要求一起交给 DeepSeek-V4-Pro；",
            "它不直接听音频瞎猜，只做严谨的汇总裁决——仅此一步，语种准确率就从 88.90% 提到 98.62%。",
        ]),
    ]
    sy = 1.24
    shs = [1.72, 1.66, 1.56]
    for (t, col, pts), sh in zip(steps, shs):
        add_rect(slide, rx, sy, rw, sh, fill=C_RED_PALE if col == C_RED else C_WHITE,
                 border=C_RED_MID if col == C_RED else C_BORDER, border_pt=0.8)
        add_rect(slide, rx, sy, 0.06, sh, fill=col, border=None)
        add_textbox(slide, rx + 0.16, sy + 0.11, rw - 0.30, 0.25, text=t, font_size=9.5, bold=True, color=col, margin=(0, 0, 0, 0))
        add_rect(slide, rx + 0.16, sy + 0.40, rw - 0.32, 0.012, fill=C_BORDER, border=None)
        tb = add_textbox(slide, rx + 0.16, sy + 0.49, rw - 0.30, sh - 0.56, margin=(0, 0, 0, 0))
        for j, pt in enumerate(pts):
            add_rich_para(tb.text_frame, [("▸ ", 7.9, True, col), (pt, 7.9, False, C_TEXT)],
                          first=(j == 0), line_spacing=1.24, space_after=4.5)
        sy += sh + 0.11


def build_slide_07_benchmark(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="考场设计 · Tag-Bench：650 条真实录音 + 500 条可控合成场景",
        tldr="为了公平考出谁填体检表最准，作者造了真实+合成双考场，并按“实际播出的声音”核对答案，绝不照抄提示词。",
        page_num=7,
        chapter_idx=1,
        takeaway="好考场决定真本事——靠真实音频核对答案加三档防蒙猜计分，给富语音标注立下了靠谱标尺。",
    )

    lx, lw = MARGIN_X, 6.72
    add_image_fit(
        slide, FIG_DIR / "fig3_tag_bench.png",
        lx, 1.24, lw, 5.14,
        pad=0.06, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="论文原图大白话解读：上半部用程序精确控制人数、语速、背景乐和回声，合成出 500 条带确切答案的录音；下半部再拼上 650 条公开真实录音。",
        caption_h=0.30, caption_size=7.0,
    )

    rx = lx + lw + 0.24
    rw = CONTENT_W - lw - 0.24
    blocks = [
        ("1,150 条双源考题（真假搭配更全面）", C_NAVY,
         "• 真实录音 650 条：选自 AMI、FLEURS、LibriSpeech、DESED、FSD50K 五个公开库，还原真实杂乱环境；\n• 可控合成 500 条：覆盖多语种及中英夹杂，把各种复杂组合都考一遍。"),
        ("396 种基础声学组合（专治疑难杂症）", C_NAVY,
         "把 11 种说话人交互模式（单人、轮流、抢话等）× 3 种语速 × 3 档噪声强度 × 有无背景乐 × 两种回声程度做交叉组合，确保不漏掉极端角落。"),
        ("反“照抄提示词当答案”（核对真声音）", C_RED,
         "合成音频不会偷懒照抄当初写的剧本提示词当真值，而是按实际渲染日志与音频实测值核定；真实录音缺失项用 Qwen3.5-Omni-Plus 补齐并经人工复核，实在听不清就保留“不确定”。"),
        ("三档防蒙猜计分规则（总分 0–2 分制）", C_RED,
         "• 答对且给出确定值：最高拿 2 分；\n• 老老实实填“不确定”：只拿 1 分（不会靠交白卷拿满分）；\n• 漏填、乱填格式错误：直接拿 0 分。\n10 项补充描述由 DeepSeek-V4-Pro 统一打分，保证公平。"),
    ]
    by = 1.24
    bhs = [1.20, 1.12, 1.32, 1.22]
    for (t, col, d), bh in zip(blocks, bhs):
        add_rect(slide, rx, by, rw, bh, fill=C_RED_PALE if col == C_RED else C_WHITE,
                 border=C_RED_MID if col == C_RED else C_BORDER, border_pt=0.8)
        add_rect(slide, rx, by, 0.06, bh, fill=col, border=None)
        add_textbox(slide, rx + 0.16, by + 0.10, rw - 0.30, 0.24, text=t, font_size=9.2, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, rx + 0.16, by + 0.38, rw - 0.30, bh - 0.44, text=d, font_size=7.7, color=C_TEXT, line_spacing=1.22, margin=(0, 0, 0, 0))
        by += bh + 0.10


def build_slide_08_exp1_bench(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="实证一 · 标注质量：真实 25/29 项、合成 24/29 项拿第一",
        tldr="不管是机器自动核对、换另一家大模型当裁判，还是请真人听音盲评，SURE-Tagger 都大幅胜出。",
        page_num=8,
        chapter_idx=2,
        takeaway="把感知专家和汇总大模型拆开组合，打出来的录音体检表比端到端大通才准出不止一个档次。",
    )

    lx, lw = MARGIN_X, 5.55
    add_image_fit(
        slide, FIG_DIR / "fig4_rps_radar.png",
        lx, 1.24, lw, 5.14,
        pad=0.05, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="论文原图大白话解读：红色曲线（SURE-Tagger）在几乎所有方向上都稳稳包住灰蓝对手，尤其“几个人说话”和“停顿节奏”领先幅度最大。",
        caption_h=0.30, caption_size=7.0,
    )

    rx = lx + lw + 0.22
    rw = CONTENT_W - lw - 0.22
    add_textbox(slide, rx, 1.24, rw, 0.24, text="Tag-Bench 各维度综合得分表（%，越高越准）",
                font_size=8.9, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))

    headers = ["测试子集 / 方法", "词汇", "说话人", "停顿", "背景声", "固定19项", "描述10项", "总分29项"]
    rows = [
        ["真实 · Qwen3-Omni-Flash", "79.52", "55.76", "53.86", "55.20", "62.74", "62.89", "62.79"],
        ["真实 · Qwen-Omni-Captioner", "50.29", "54.00", "49.74", "57.64", "52.70", "48.44", "51.23"],
        ["真实 · SURE-Tagger", "84.38", "80.62", "81.84", "81.07", "82.16", "65.09", "76.28"],
        ["合成 · Qwen3-Omni-Flash", "66.48", "42.29", "50.79", "50.44", "53.44", "55.67", "54.21"],
        ["合成 · Qwen-Omni-Captioner", "55.41", "75.94", "66.51", "63.15", "64.78", "61.17", "63.54"],
        ["合成 · SURE-Tagger", "94.46", "79.10", "80.94", "82.20", "84.99", "67.27", "78.88"],
        ["合并 1,150 条 · SURE-Tagger", "86.84", "81.01", "81.48", "82.15", "83.19", "66.04", "77.28"],
    ]
    tbl_sh = slide.shapes.add_table(len(rows) + 1, 8, Inches(rx), Inches(1.52), Inches(rw), Inches(2.50))
    tbl = tbl_sh.table
    for ci, w in enumerate([1.88, 0.63, 0.66, 0.63, 0.65, 0.72, 0.72, 0.713]):
        tbl.columns[ci].width = Inches(w)
    tbl.rows[0].height = Inches(0.32)
    for ci, h in enumerate(headers):
        style_table_cell(tbl.cell(0, ci), h, size=6.9, bold=True, color=C_WHITE, bg=C_NAVY,
                         align=PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER, border_hex="1F3A5F", pad_lr=0.025)
    for ri, rdata in enumerate(rows):
        tbl.rows[ri + 1].height = Inches(0.31)
        is_sure = ri in (2, 5, 6)
        for ci, val in enumerate(rdata):
            style_table_cell(
                tbl.cell(ri + 1, ci), val, size=6.9,
                bold=is_sure and ci in (0, 7),
                color=C_RED_DARK if (is_sure and ci in (0, 7)) else C_TEXT,
                bg=C_RED_PALE if is_sure else (C_BG_LIGHT if ri % 2 == 1 else C_WHITE),
                align=PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER,
                border_hex="F6C8CA" if is_sure else "D9D9D9", pad_lr=0.025
            )

    ev = [
        ("79.5%", "人工盲评绝对偏好", "200 条独立对比中 159 条选 SURE-Tagger；其中“几个人说话”赢 95.0%，“停顿节奏”赢 90.0%。", C_RED),
        ("换裁判仍第 1", "排除“偏袒自己人”嫌疑", "把补充描述的打分裁判换成 Grok 4.7 后排名不变：SURE-Tagger 66.45 > Omni-Flash 64.90 > 自由描述 50.72。", C_NAVY),
        ("59.1%", "按标签重新合成音频听测", "把体检单交给合成工具还原声音让人盲听：59.1% 偏爱 SURE-Tagger，仅 27.3% 选自由描述。", C_NAVY),
    ]
    for i, (v, t, d, col) in enumerate(ev):
        ey = 4.18 + i * 0.76
        add_rect(slide, rx, ey, rw, 0.68, fill=C_RED_PALE if col == C_RED else C_BG_LIGHT,
                 border=C_RED_MID if col == C_RED else C_BORDER, border_pt=0.75)
        add_rect(slide, rx, ey, 0.055, 0.68, fill=col, border=None)
        add_textbox(slide, rx + 0.14, ey + 0.06, 1.32, 0.56, text=v, font_size=11.0, bold=True, color=col,
                    align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_textbox(slide, rx + 1.56, ey + 0.09, rw - 1.70, 0.22, text=t, font_size=8.4, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, rx + 1.56, ey + 0.33, rw - 1.70, 0.30, text=d, font_size=7.0, color=C_TEXT, line_spacing=1.18, margin=(0, 0, 0, 0))


def build_slide_09_exp2_diag(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="实证二 · 定位短板：聚出 6 类声音环境，扒出 7 款模型死角",
        tldr="跨 10 个数据集按声音特征聚成 6 类场景后，发现几乎所有大牌模型都在“极短又吵”的录音上集体翻车。",
        page_num=9,
        chapter_idx=2,
        takeaway="体检表定位错因的能力是自由描述的 15.8 倍——模型的盲区第一次真正看得见、摸得着。",
    )

    lx, lw = MARGIN_X, 5.45
    add_image_fit(
        slide, FIG_DIR / "fig5_mds_space.png",
        lx, 1.24, lw, 2.52,
        pad=0.05, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="论文原图大白话解读：不同数据集的录音在声学特征上其实高度重叠，靠“数据集名字”分组太粗糙。",
        caption_h=0.28, caption_size=6.8,
    )
    add_image_fit(
        slide, FIG_DIR / "fig6_hotwer.png",
        lx, 3.88, lw, 2.50,
        pad=0.05, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="论文原图大白话解读：把多个条件一叠加，短录音遇到高非人声杂音时错误率立刻飙红。",
        caption_h=0.28, caption_size=6.8,
    )

    rx = lx + lw + 0.22
    rw = CONTENT_W - lw - 0.22
    add_textbox(slide, rx, 1.24, rw, 0.24, text="7 款主流语音识别模型在 6 类声音环境下的词/字错率（%，越红越惨）",
                font_size=8.3, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))

    headers = ["模型名称", "中长干声", "短且很吵", "短中混响", "长且纯净", "极短稀疏", "短噪带乐"]
    rows = [
        ["Parakeet-TDT", "15.47", "48.06", "14.84", "20.18", "100.00", "100.00"],
        ["Qwen3-ASR-1.7B", "14.70", "21.53", "12.59", "5.12", "86.36", "17.26"],
        ["MOSS-Transcribe", "12.50", "36.43", "12.83", "15.03", "55.71", "91.30"],
        ["SenseVoiceSmall", "10.04", "25.00", "10.00", "13.67", "18.18", "34.78"],
        ["Whisper large-v3 turbo", "17.82", "51.55", "18.35", "17.82", "104.55", "130.43"],
        ["Granite Speech 4.1", "15.51", "24.81", "16.04", "22.06", "33.33", "73.91"],
        ["FunASR-Flash", "13.90", "19.85", "13.03", "11.25", "86.36", "13.57"],
    ]
    tbl_sh = slide.shapes.add_table(len(rows) + 1, 7, Inches(rx), Inches(1.52), Inches(rw), Inches(2.68))
    tbl = tbl_sh.table
    for ci, w in enumerate([1.72, 0.82, 0.82, 0.82, 0.82, 0.85, 0.853]):
        tbl.columns[ci].width = Inches(w)
    tbl.rows[0].height = Inches(0.34)
    for ci, h in enumerate(headers):
        style_table_cell(tbl.cell(0, ci), h, size=7.1, bold=True, color=C_WHITE, bg=C_NAVY,
                         align=PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER, border_hex="1F3A5F", pad_lr=0.025)
    for ri, rdata in enumerate(rows):
        tbl.rows[ri + 1].height = Inches(0.334)
        for ci, val in enumerate(rdata):
            bg = C_BG_LIGHT if ri % 2 == 1 else C_WHITE
            fg = C_TEXT
            bold = (ci == 0)
            if ci > 0:
                num = float(val)
                if num >= 70:
                    bg, fg, bold = RGBColor(0xF6, 0xC8, 0xCA), C_RED_DARK, True
                elif num >= 30:
                    bg, fg = C_AMBER_BG, C_AMBER_TXT
                elif num <= 10:
                    bg, fg = C_GREEN_BG, C_GREEN_TXT
            style_table_cell(tbl.cell(ri + 1, ci), val, size=7.2, bold=bold, color=fg, bg=bg,
                             align=PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER, pad_lr=0.025)

    # Explanation power highlight card
    add_rect(slide, rx, 4.38, rw, 1.02, fill=C_RED_PALE, border=C_RED_MID, border_pt=0.85)
    add_rect(slide, rx, 4.38, 0.065, 1.02, fill=C_RED, border=None)
    add_textbox(slide, rx + 0.18, 4.50, 1.72, 0.78, text="15.8 倍", font_size=22.0, bold=True, color=C_RED,
                align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_textbox(slide, rx + 2.00, 4.52, rw - 2.18, 0.24, text="定位“为什么会识别错”的解释力暴涨",
                font_size=9.1, bold=True, color=C_RED_DARK, margin=(0, 0, 0, 0))
    add_textbox(slide, rx + 2.00, 4.80, rw - 2.18, 0.48,
                text="在 Qwen3-ASR-1.7B 上，SURE-Tagger 聚类解释力达到 0.348（Whisper 更高达 0.366），而自由描述聚类只有 0.022——差距 15.8 倍。",
                font_size=7.6, color=C_TEXT, line_spacing=1.22, margin=(0, 0, 0, 0))

    add_rect(slide, rx, 5.54, rw, 0.84, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.75)
    add_textbox(slide, rx + 0.16, 5.62, rw - 0.32, 0.68,
                text="震撼发现：500 条英文录音里，Qwen3-ASR-1.7B 遇到“短于 3 秒”错误率就飙到 47.6%；如果再叠加“空白杂音占 25% 以上”，直接崩到 83.8%。而且这 6 类声音完全没看数据集名字或参考答案就能自动聚出来！",
                font_size=7.7, color=C_TEXT, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.24, margin=(0, 0, 0, 0))


def build_slide_10_exp3_select(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="实证三 · 1 小时挑数：精准挑数降错 14.3%，乱挑反而变差",
        tldr="只给 1 小时微调预算时，按体检单找出短板再补课能让 Qwen3-ASR-1.7B 稳步降错；随机或自由描述挑数都越练越差。",
        page_num=10,
        chapter_idx=2,
        takeaway="大模型基座越强，乱喂数据越容易学歪——精准挑对 1 小时数据，远胜盲目多训海量音频。",
    )

    lx, lw = MARGIN_X, 7.25
    add_image_fit(
        slide, FIG_DIR / "chart_finetune_1h.png",
        lx, 1.24, lw, 4.98,
        pad=0.05, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="图：左图强底座 Qwen3-ASR-1.7B 基础错率 5.50%，只有 SURE-Tagger 挑出的 1 小时稳降到 4.71%；右图在弱底座 Whisper-small 上同样验证有效。",
        caption_h=0.30, caption_size=7.0,
    )

    rx = lx + lw + 0.22
    rw = CONTENT_W - lw - 0.22
    add_rect(slide, rx, 1.24, rw, 1.98, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.8)
    add_rect(slide, rx, 1.24, rw, 0.34, fill=C_NAVY, border=None)
    add_textbox(slide, rx + 0.16, 1.24, rw - 0.32, 0.34, text="定向挑数只要 4 步（完全不偷看考题）",
                font_size=8.8, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    steps = [
        "① 从 10 个来源准备 10,000 条隔离候选录音池",
        "② 按体检表把录音分成 6 类声音环境簇",
        "③ 算出每类环境当前错得多惨（越惨权重越高）",
        "④ 凑满正好 1 小时（3,600 秒）做全参微调 1 轮",
    ]
    tb = add_textbox(slide, rx + 0.16, 1.68, rw - 0.32, 1.44, margin=(0, 0, 0, 0))
    for j, st in enumerate(steps):
        add_rich_para(tb.text_frame, [(st, 8.0, j == 2, C_RED_DARK if j == 2 else C_TEXT)],
                      first=(j == 0), line_spacing=1.28, space_after=7)

    cards = [
        ("零考题泄漏也赢最猛", C_RED,
         "只看候选池自己估短板（完全不碰评测集），Qwen3-ASR-1.7B 错率就从 5.50% 降到 4.71%（相对少错 14.3%），而且 3 次随机重复全赢，波动极小（±0.08）。"),
        ("强模型乱喂数据会退化", C_NAVY,
         "同样 1 小时，随机抓取变成 6.17%（变差 12.3%），按自由描述挑数更是飙到 6.83%（变差 24.4%），说明强模型最怕低质或不匹配数据干扰。"),
        ("换弱模型也能大幅提分", C_NAVY,
         "在较弱的 Whisper-small（基础错率 36.84%）上，按诊断集定向挑数降到 31.65%（少错 14.1%），是唯一 3 次实验全胜基线的方案。"),
    ]
    cy = 3.36
    for t, col, d in cards:
        add_rect(slide, rx, cy, rw, 0.90, fill=C_RED_PALE if col == C_RED else C_BG_LIGHT,
                 border=C_RED_MID if col == C_RED else C_BORDER, border_pt=0.75)
        add_rect(slide, rx, cy, 0.055, 0.90, fill=col, border=None)
        add_textbox(slide, rx + 0.14, cy + 0.08, rw - 0.24, 0.22, text=t, font_size=8.6, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, rx + 0.14, cy + 0.33, rw - 0.24, 0.50, text=d, font_size=7.3, color=C_TEXT, line_spacing=1.20, margin=(0, 0, 0, 0))
        cy += 1.00


def build_slide_11_critique(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="深度防坑：绝不是靠“交白卷”刷分，落地还要跨过三道坎",
        tldr="把所有“不确定”强行扣成 0 分，SURE-Tagger 仍稳稳拿 74.91%；但真正大规模落地还得解决成本与自评误差。",
        page_num=11,
        chapter_idx=2,
        takeaway="排除刷分水分后方法依然过硬；工业界要做的，是把大模型裁决变便宜，并留一小批黄金诊断集兜底。",
    )

    lx, lw = MARGIN_X, 6.72
    add_image_fit(
        slide, FIG_DIR / "chart_null_ablation.png",
        lx, 1.24, lw, 4.98,
        pad=0.05, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="图：左图 SURE-Tagger 填“不确定”的比例仅 5.6%（自由描述高达 78.3%）；右图换成最严“不确定计 0 分”后，自由描述暴跌 38.4 分，SURE-Tagger 稳如泰山。",
        caption_h=0.30, caption_size=7.0,
    )

    rx = lx + lw + 0.24
    rw = CONTENT_W - lw - 0.24
    add_textbox(slide, rx, 1.24, rw, 0.24, text="大规模落地必须直面的 3 个现实门槛与解法",
                font_size=9.0, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))

    risks = [
        ("门槛 1 · 闭源大模型汇总太贵", C_RED,
         "问题：如果给百万小时海量录音逐条调用 DeepSeek-V4-Pro 汇总填表，账单和吞吐压力都会很大。",
         "破局：先用声学规则粗筛分桶，再把汇总裁决经验教给一个 70～80 亿参数的本地轻量小模型去批量干活。"),
        ("门槛 2 · 弱模型自评候选池带噪", C_NAVY,
         "问题：Whisper-small 这种较弱模型靠自己估计候选池短板时，只降错 2.6%（远不如有干净诊断集指导时的 14.1%）。",
         "破局：保留一小份几百到上千条的高质量“黄金小诊断集”专门摸底，避免弱模型自己把自己带偏。"),
        ("门槛 3 · 副语言空白与小语种误差", C_NAVY,
         "问题：情感、口音、韵律等第四维目前还没纳入评分；遇到冷门语种或极重方言，前端小工具仍可能判错。",
         "破局：给小工具加上把握度门槛，把高不确定的“疑难录音”单独挑出来送给人工或更强模型复核。"),
    ]
    ry = 1.56
    for t, col, prob, fix in risks:
        add_rect(slide, rx, ry, rw, 1.48, fill=C_RED_PALE if col == C_RED else C_WHITE,
                 border=C_RED_MID if col == C_RED else C_BORDER, border_pt=0.8)
        add_rect(slide, rx, ry, 0.06, 1.48, fill=col, border=None)
        add_textbox(slide, rx + 0.16, ry + 0.12, rw - 0.30, 0.24, text=t, font_size=9.2, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, rx + 0.16, ry + 0.42, rw - 0.30, 0.46, text=prob, font_size=7.6, color=C_TEXT, line_spacing=1.20, margin=(0, 0, 0, 0))
        add_rect(slide, rx + 0.16, ry + 0.92, rw - 0.32, 0.44, fill=C_GREEN_BG, border=C_GREEN_TXT, border_pt=0.55)
        add_textbox(slide, rx + 0.24, ry + 0.95, rw - 0.46, 0.38, text=fix, font_size=7.3, color=C_GREEN_TXT,
                    valign=MSO_ANCHOR.MIDDLE, line_spacing=1.18, margin=(0, 0, 0, 0))
        ry += 1.60


def build_slide_12_roadmap(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="落地路线：借鉴这套思路搭起“体检—挑数—补练”数据飞轮",
        tldr="思必驰已把 SURE-Tagger 用在自研模型 aispeech-ASR-1206 上；我们也可以分三阶段低成本引入。",
        page_num=12,
        chapter_idx=2,
        takeaway="把离线标注升级成可检索、可审计的标准化“体检单”，是语音大模型持续降本增效的胜负手。",
    )

    # Industrial validation strip
    add_rect(slide, MARGIN_X, 1.24, CONTENT_W, 0.56, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.8)
    add_rect(slide, MARGIN_X, 1.24, 0.07, 0.56, fill=C_RED, border=None)
    tb = add_textbox(slide, MARGIN_X + 0.18, 1.24, CONTENT_W - 0.32, 0.56, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_rich_para(tb.text_frame, [
        ("产业真实案例｜", 9.0, True, C_RED_DARK),
        ("思必驰与上海交通大学联合推出的 ", 8.5, False, C_BLACK),
        ("aispeech-ASR-1206（基于 Qwen3-ASR）", 8.5, True, C_NAVY),
        ("，正是靠 SURE-Tagger 精准挑选英语训练数据，最终助推其旗舰系统拿下国际公开英语排行榜开源第一（平均词错率 4.70%）。", 8.5, False, C_BLACK),
    ], first=True, line_spacing=1.18, space_after=0)

    lx, lw = MARGIN_X, 7.35
    phases = [
        ("第一阶段 · 0 到 1 个月", "先把“录音体检表”建起来", C_RED, [
            "做什么：针对自家业务语种（中文/方言/混语），定好五维体检表并接通现成轻量小工具。",
            "怎么验收：建好 1,000 条黄金小诊断集，定位出自家模型最容易错的前 3 类声音环境。",
        ]),
        ("第二阶段 · 1 到 3 个月", "跑通“精准挑数补短板”", C_NAVY, [
            "做什么：按体检结果去候选数据池定向抓 1%–5% 的短板录音，加上反向听音洗脏标注。",
            "怎么验收：同样小预算微调，让最难场景词错率相对下降至少 10%，且不伤害干净场景。",
        ]),
        ("第三阶段 · 3 到 6 个月", "蒸馏降本 + 自动数据飞轮", C_NAVY, [
            "做什么：把汇总填表能力蒸馏到本地轻量模型，把情感、口音和方言维度逐步补齐。",
            "怎么验收：实现“线上难例回流 → 自动体检 → 定向合成与挑数 → 小模型定期升级”闭环。",
        ]),
    ]
    py = 1.98
    for tag, ptitle, col, bullets in phases:
        add_rect(slide, lx, py, lw, 1.38, fill=C_RED_PALE if col == C_RED else C_BG_LIGHT,
                 border=C_RED_MID if col == C_RED else C_BORDER, border_pt=0.8)
        add_rect(slide, lx, py, 0.06, 1.38, fill=col, border=None)
        add_pill(slide, lx + 0.18, py + 0.14, 1.62, 0.24, tag, fg=C_WHITE, bg=col, border=col, font_size=7.0)
        add_textbox(slide, lx + 1.92, py + 0.12, lw - 2.10, 0.28, text=ptitle, font_size=10.2, bold=True, color=C_BLACK, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        tb = add_textbox(slide, lx + 0.18, py + 0.48, lw - 0.36, 0.82, margin=(0, 0, 0, 0))
        for j, b in enumerate(bullets):
            lead, rest = b.split("：", 1)
            add_rich_para(tb.text_frame, [(f"▸ {lead}：", 8.2, True, col), (rest, 8.1, False, C_TEXT)],
                          first=(j == 0), line_spacing=1.24, space_after=5)
        py += 1.50

    rx = lx + lw + 0.24
    rw = CONTENT_W - lw - 0.24
    add_image_fit(
        slide, FIG_DIR / "gen_flywheel_visual.png",
        rx, 1.98, rw, 4.38,
        pad=0.06, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="示意图：从“体检找短板”到“定向挑数补练”的持续升级飞轮。",
        caption_h=0.28, caption_size=7.1,
    )


def main() -> None:
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    builders = [
        build_slide_01_cover,
        build_slide_02_overview,
        build_slide_03_motivation,
        build_slide_04_comparison,
        build_slide_05_schema,
        build_slide_06_pipeline,
        build_slide_07_benchmark,
        build_slide_08_exp1_bench,
        build_slide_09_exp2_diag,
        build_slide_10_exp3_select,
        build_slide_11_critique,
        build_slide_12_roadmap,
    ]
    for fn in builders:
        fn(prs)
    prs.save(str(OUT_PPTX))
    print(f"[OK] Built {OUT_PPTX} ({len(prs.slides)} slides, {OUT_PPTX.stat().st_size // 1024} KB)")


if __name__ == "__main__":
    main()
