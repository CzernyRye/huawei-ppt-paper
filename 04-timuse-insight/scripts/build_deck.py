#!/usr/bin/env python3
"""Build a 12-slide plain-Chinese Huawei-style PPTX for TIMUSE Paper Insight.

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
OUT_PPTX = BASE_DIR / "TIMUSE_论文深度洞察.pptx"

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

FONT_CN = "Noto Sans CJK SC"
SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)
MARGIN_X = 0.48
CONTENT_W = 13.333 - 2 * MARGIN_X
TOTAL_SLIDES = 12
FOOTER_DEFAULT = "数据来源：TIMUSE 论文（上海交通大学 × 清华大学，2026 年 10 月，arXiv:2610.34814）及思必驰公开技术报告"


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
                text="语音论文通俗洞察 · 大白话精简版（arXiv:2610.34814）",
                font_size=10.3, bold=True, color=C_RED, margin=(0, 0, 0, 0))

    tb = add_textbox(slide, 0.72, 1.30, 6.45, 1.66, margin=(0, 0, 0, 0))
    add_rich_para(tb.text_frame, [("TIMUSE 论文深度洞察", 29.5, True, C_BLACK)],
                  first=True, line_spacing=1.14, space_after=6)
    add_rich_para(tb.text_frame, [("请“擅长做填空”的文本大模型\n先补词意再修音色，破解极吵语音修复", 18.4, True, C_BLACK)],
                  line_spacing=1.32, space_after=0)

    add_rect(slide, 0.72, 3.04, 1.70, 0.055, fill=C_RED, border=None)

    add_rect(slide, 0.72, 3.28, 6.32, 1.48, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.85)
    add_rect(slide, 0.72, 3.28, 0.075, 1.48, fill=C_NAVY, border=None)
    add_textbox(slide, 0.94, 3.38, 5.8, 0.24, text="这篇论文讲什么（一眼看懂）",
                font_size=9.6, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    add_textbox(slide, 0.94, 3.66, 5.90, 0.98,
                text="传统极吵语音修复常常“修得虽然干净，但把原话改错或换了嗓音”。TIMUSE 把任务聪明地拆成两步：第一步请擅长“看上下文做填空”的文本大模型先把听不清的词意补回来；第二步再死死锁住原录音音色，还原出干净清晰的声音。同条件评测横扫全部 12 项第一！",
                font_size=8.9, color=C_TEXT, line_spacing=1.32, margin=(0, 0, 0, 0))

    cards = [
        ("12 / 12 全第一", "同数据步数横扫两大评测"),
        ("听感 3.225 登顶", "干净度与自然度全场最高"),
        ("快近 10 倍实时", "RTX 5090 一秒修 9.6 秒"),
    ]
    cw, gap = 2.02, 0.13
    for i, (k, v) in enumerate(cards):
        cx = 0.72 + i * (cw + gap)
        add_rect(slide, cx, 5.04, cw, 0.86, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.75)
        add_rect(slide, cx, 5.04, cw, 0.05, fill=C_RED if i == 0 else C_NAVY, border=None)
        add_textbox(slide, cx + 0.10, 5.20, cw - 0.20, 0.30, text=k, font_size=10.5, bold=True,
                    color=C_RED_DARK if i == 0 else C_NAVY, margin=(0, 0, 0, 0))
        add_textbox(slide, cx + 0.10, 5.54, cw - 0.20, 0.24, text=v, font_size=7.2, color=C_SUB, margin=(0, 0, 0, 0))

    add_image_fit(slide, FIG_DIR / "cover_timuse_visual.png", 7.35, 1.15, 5.45, 4.75,
                  pad=0.06, frame_border=C_BORDER, frame_fill=C_WHITE)

    add_rect(slide, 0.72, 6.72, 11.89, 0.015, fill=C_BORDER, border=None)
    add_textbox(slide, 0.72, 6.84, 9.6, 0.28,
                text="汇报版 · 原生可编辑 · 共 12 页 · 无演讲稿（上海交通大学 × 清华大学 · 通俗中文讲解）",
                font_size=8.0, color=C_MUTED, margin=(0, 0, 0, 0))
    add_textbox(slide, 11.0, 6.84, 1.61, 0.28, text="2026 年 12 月",
                font_size=8.0, color=C_MUTED, align=PP_ALIGN.RIGHT, margin=(0, 0, 0, 0))


def build_slide_02_overview(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="全篇导读：三步看懂怎么让“做填空”的大模型修好极吵语音",
        tldr="只讲三件事：老修复方法为什么总改错原话、TIMUSE 怎么分两步巧解、实测有多强以及工业界怎么防幻觉。",
        page_num=2,
        takeaway="把“补词意”和“修音色”拆开，再借文本大模型的语言常识兜底，是解决极吵烂录音最聪明的打法。",
    )

    add_rect(slide, MARGIN_X, 1.24, CONTENT_W, 1.08, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.8)
    add_rect(slide, MARGIN_X, 1.24, 0.075, 1.08, fill=C_RED, border=None)
    add_textbox(slide, MARGIN_X + 0.22, 1.34, 2.6, 0.24, text="用一句话讲完这篇论文",
                font_size=9.5, bold=True, color=C_RED_DARK, margin=(0, 0, 0, 0))
    tb = add_textbox(slide, MARGIN_X + 0.22, 1.62, CONTENT_W - 0.44, 0.60, margin=(0, 0, 0, 0))
    add_rich_para(tb.text_frame, [
        ("TIMUSE 把修语音拆成", 11.0, False, C_TEXT),
        ("“先补词意、再修音色”", 11.0, True, C_NAVY),
        ("两步：先给冻结的 ", 11.0, False, C_TEXT),
        ("Dream-v0-Instruct-7B", 11.0, True, C_RED),
        (" 挂轻量外挂做整句双向填空，再靠保留原声音色的重建器还原 24 kHz 清晰人声，打破了", 11.0, False, C_TEXT),
        ("“好听就改错字”", 11.0, True, C_NAVY),
        ("的死循环。", 11.0, False, C_TEXT),
    ], first=True, line_spacing=1.30, space_after=0)

    chapters = [
        ("01", "痛点与思路", "第 3–4 页", C_NAVY, [
            "旧模型常陷入“好听却把原话改错”的跷跷板",
            "同时管词意和音色负担太重，音色容易跑偏",
            "对比四代语音修复路线，看清各自优缺点",
            "讲明为什么“双向填空”胜过“从左到右猜”",
        ]),
        ("02", "原理怎么用", "第 5–7 页", C_RED, [
            "两步分工：语义修复补内容 + 声学重建锁音色",
            "揉合 Whisper large-v3 全部隐藏层信息",
            "“只引导词意、死锁原音色”的还原巧招",
            "英 66 : 中 11 : 多语 22 配比与两阶段课程",
        ]),
        ("03", "效果与落地", "第 8–12 页", C_NAVY, [
            "URGENT 2026 国际评测听感与自然度全场第一",
            "控变量公平对决横扫全部 12 项指标第一",
            "越烂的录音文本常识越管用（消融拆账）",
            "思必驰瘦身成 Dream-GSR 并严禁直接转写",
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
        ("1.62 亿", "可训练轻量外挂参数", "冻住 70 亿大底座省钱省显存", C_NAVY),
        ("+5.80 点", "URGENT 2026 保真领先", "控变量比 SenSE 准出 5.8 个点", C_RED),
        ("0.640", "音色相似度得分", "比同条件 SenSE 高出 +0.117", C_NAVY),
        ("2 步 + 8 步", "极简高速推理流程", "2 步填空 + 8 步还原，快近 10 倍", C_RED),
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
        title="传统痛点：为什么语音修复总在“好听”和“不改错原话”间摇摆？",
        tldr="老方法遇到严重噪音、丢包和爆音时，要么不敢修留杂音，要么修得很像干净录音却悄悄把原话改掉了。",
        page_num=3,
        chapter_idx=0,
        takeaway="声音都烂到听不见字时，只靠声学信号根本救不回来——必须请“懂语言常识的大脑”来帮忙补全。",
    )

    lx, lw = MARGIN_X, 5.55
    add_rect(slide, lx, 1.24, lw, 3.04, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.8)
    add_rect(slide, lx, 1.24, lw, 0.36, fill=C_NAVY, border=None)
    add_textbox(slide, lx + 0.16, 1.24, lw - 0.32, 0.36, text="URGENT 2026 实测：老一代修复模型经常把原话改错",
                font_size=8.9, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    bars = [
        ("AnyEnhance", 53.51, "0.451", C_MUTED),
        ("UniSE", 59.22, "0.508", C_MUTED),
        ("LLaSE-G1", 61.23, "0.460", C_MUTED),
        ("Metis-SE", 74.80, "0.511", C_NAVY),
        ("TIMUSE（本论文）", 80.61, "0.640", C_RED),
    ]
    for i, (name, acc, spk, col) in enumerate(bars):
        by = 1.78 + i * 0.46
        add_textbox(slide, lx + 0.16, by, 1.48, 0.28, text=name, font_size=7.9,
                    bold=(i == 4), color=C_RED_DARK if i == 4 else C_BLACK, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        track_w = 2.65
        add_rect(slide, lx + 1.66, by + 0.05, track_w, 0.20, fill=C_BG_GRAY, border=None)
        add_rect(slide, lx + 1.66, by + 0.05, track_w * (acc / 100.0), 0.20, fill=col, border=None)
        add_textbox(slide, lx + 4.38, by, 1.05, 0.28, text=f"{acc:.1f}% · 音色 {spk}", font_size=7.0,
                    bold=(i == 4), color=C_RED_DARK if i == 4 else C_SUB, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    add_rect(slide, lx, 4.44, lw, 1.94, fill=C_WHITE, border=C_BORDER, border_pt=0.8)
    add_textbox(slide, lx + 0.16, 4.54, lw - 0.32, 0.24, text="真实世界里的 6 种“烂录音”常常一起出现",
                font_size=9.0, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    defects = ["背景强噪声", "房间大回声", "电话窄频带", "破音硬削波", "网络丢包断句", "压缩编解码失真"]
    dw, dh = (lw - 0.52) / 3, 0.46
    for i, df in enumerate(defects):
        dx = lx + 0.16 + (i % 3) * (dw + 0.10)
        dy = 4.88 + (i // 3) * (dh + 0.12)
        add_pill(slide, dx, dy, dw, dh, df, fg=C_NAVY, bg=C_NAVY_PALE, border=C_NAVY_BORDER, font_size=8.0)
    add_textbox(slide, lx + 0.16, 5.98, lw - 0.32, 0.30,
                text="多种损毁叠一起时，声学特征几乎面目全非，必须靠语言上下文才能把丢失的词猜回来。",
                font_size=7.4, color=C_SUB, margin=(0, 0, 0, 0))

    rx = lx + lw + 0.24
    rw = CONTENT_W - lw - 0.24
    challs = [
        ("1", "“听着好听”和“原话没改”很难兼得", C_RED,
         "生成式修复虽然能把沙沙声抹平、让人声像播音员一样干净，但太爱自由发挥了，容易把原本听不清的词换成另一个听着顺耳的错词。"),
        ("2", "一个模型同时管“词意”和“音色”太累", C_NAVY,
         "AnyEnhance、UniSE 等方法试图用同一套声学编码同时记住说了啥和是谁在说，结果两头都顾不好——字词保真跌到 53%～59%，音色也不像本人。"),
        ("3", "从左到右逐个猜，看不到后面的线索", C_NAVY,
         "虽然 SenSE 改用了抓重点词意的语义编码，但它像写作文一样只能从左往右逐个往后猜，遇到前半句听不清时，根本没法借后半句的线索来反推。"),
        ("4", "从零学语言规律，极端烂录音猜不动", C_RED,
         "大多数修复模型只在有限的语音数据上从零训练，语言常识远不如见过海量文章的文本大模型丰富，声音损毁越严重差距越大。"),
    ]
    for i, (num, t, col, d) in enumerate(challs):
        yy = 1.24 + i * 1.32
        add_rect(slide, rx, yy, rw, 1.18, fill=C_RED_PALE if col == C_RED else C_WHITE,
                 border=C_RED_MID if col == C_RED else C_BORDER, border_pt=0.8)
        add_rect(slide, rx, yy, 0.06, 1.18, fill=col, border=None)
        add_badge(slide, rx + 0.18, yy + 0.18, num, size=0.27, bg=col, font_size=9.0)
        add_textbox(slide, rx + 0.54, yy + 0.16, rw - 0.70, 0.26, text=t, font_size=9.7, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, rx + 0.54, yy + 0.48, rw - 0.70, 0.60, text=d, font_size=8.0, color=C_TEXT, line_spacing=1.25, margin=(0, 0, 0, 0))


def build_slide_04_paradigms(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="路线对比：四代语音修复演进，为什么选“文本填空大模型”？",
        tldr="语音修复整句音频全摆在眼前，天生最适合“前后文一起看做填空”的文本扩散大模型。",
        page_num=4,
        chapter_idx=0,
        takeaway="TIMUSE 第一次把预训练文本填空大模型（Dream-v0-Instruct-7B）搬进语音修复，既补强了语言常识又保留了扩展空间。",
    )

    headers = ["技术流派", "代表模型", "修什么东西", "怎么生成", "看上下文视野", "优缺点一句话总结"]
    rows = [
        ["第一代\n连续波形派", "BSRNN-Flow\nUniPASE", "直接修连续频谱\n或波形", "回归 / 连续\n流匹配", "通常双向", "原话保真度最高（UniPASE 达 86.85%），\n但极度损毁时很难“无中生有”补回好听音质"],
        ["第二代\n声学码本派", "AnyEnhance\nUDSE / UniSE", "把词意和音色\n揉成一套声学码", "掩码填空或\n从左到右", "部分双向", "听感可以做得不错，但一个大脑管两件事太累，\n字词保真掉到 53%～61%，音色容易跑偏"],
        ["第三代\n单向语义派", "SenSE\nMetis-SE", "先修语义编码，\n再还原成波形", "从左到右\n逐个往后猜", "只能看左边", "分两步明显更保真（80.46%），\n但前半句烂掉时看不到后半句线索"],
        ["第四代\n文本填空派", "TIMUSE\n（本论文）", "先修语义编码，\n再锁音色还原", "整句双向填空\n（2 步搞定）", "左右全看见！", "借文本大模型常识补词意 + 死锁原音色，\n听感与自然度双登顶，同条件 12 项全胜"],
    ]
    tbl_sh = slide.shapes.add_table(len(rows) + 1, 6, Inches(MARGIN_X), Inches(1.24), Inches(CONTENT_W), Inches(3.18))
    tbl = tbl_sh.table
    for ci, cw in enumerate([1.65, 1.75, 2.00, 1.65, 1.55, 3.773]):
        tbl.columns[ci].width = Inches(cw)
    tbl.rows[0].height = Inches(0.40)
    for ci, h in enumerate(headers):
        style_table_cell(tbl.cell(0, ci), h, size=8.1, bold=True, color=C_WHITE, bg=C_NAVY,
                         align=PP_ALIGN.LEFT, border_hex="1F3A5F", pad_lr=0.05)
    for ri, rdata in enumerate(rows):
        tbl.rows[ri + 1].height = Inches(0.695)
        is_ours = (ri == 3)
        for ci, val in enumerate(rdata):
            style_table_cell(
                tbl.cell(ri + 1, ci), val, size=7.6,
                bold=(ci == 0) or (is_ours and ci in (3, 4)),
                color=C_RED_DARK if (is_ours and ci in (0, 4)) else (C_NAVY if ci == 0 else C_TEXT),
                bg=C_RED_PALE if is_ours else (C_BG_LIGHT if ri % 2 == 1 else C_WHITE),
                align=PP_ALIGN.LEFT, border_hex="F6C8CA" if is_ours else "D9D9D9", pad_lr=0.05
            )

    qas = [
        ("为什么“双向填空”比“从左到右猜”强？", C_RED,
         "就像你做完形填空题：一整句话都印在试卷上，当然要结合前面和后面一起填！修语音也一样，整段录音已经录好了，能同时看前后文当然猜得更准（后文消融证明整整多出 +5.99 个百分点）。"),
        ("为什么要借“文本大模型”的脑子当底座？", C_NAVY,
         "Dream-v0-Instruct-7B 在海量文字上练过“看上下文补缺词”。当声音被噪声或丢包砸得稀烂时，它天生懂哪些词搭在一起合情合理，能把缺失语义稳稳救回来。"),
        ("为什么还留了一个“指令入口”？", C_NAVY,
         "模型顺手预留了文字指令槽位，现在专心做通用语音修复，以后只要换不同指令，就能顺势扩展成“只留主讲人”“按文字修音频”等全能语音工具。"),
    ]
    qw = (CONTENT_W - 0.36) / 3
    for i, (t, col, d) in enumerate(qas):
        qx = MARGIN_X + i * (qw + 0.18)
        add_rect(slide, qx, 4.66, qw, 1.72, fill=C_RED_PALE if col == C_RED else C_BG_LIGHT,
                 border=C_RED_MID if col == C_RED else C_BORDER, border_pt=0.8)
        add_rect(slide, qx, 4.66, qw, 0.055, fill=col, border=None)
        add_textbox(slide, qx + 0.16, 4.84, qw - 0.32, 0.28, text=t, font_size=9.4, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, qx + 0.16, 5.18, qw - 0.32, 1.06, text=d, font_size=8.0, color=C_TEXT, line_spacing=1.28, margin=(0, 0, 0, 0))


def build_slide_05_overview_arch(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="两步分工总览：第一步专心补词意，第二步专门把音色修好听",
        tldr="把难活拆给两位专家——先用 2 步填空把“说了什么”补准，再用 8 步重建把“谁在说、好不好听”还原出来。",
        page_num=5,
        chapter_idx=1,
        takeaway="各管各的才不会打架：第一步只负责“内容对”，第二步只负责“像本人且干净清澈”。",
    )

    add_image_fit(
        slide, FIG_DIR / "fig1_timuse_overview.png",
        MARGIN_X, 1.24, CONTENT_W, 3.62,
        pad=0.06, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="论文原图大白话解读：上半部（第一步）把烂录音交给 Whisper 编码器多层融合，再由挂了轻量外挂的文本大模型做填空，输出干净词意编码；下半部（第二步）把词意编码和原录音音色一起还原成 24 kHz 清晰人声。",
        caption_h=0.32, caption_size=7.0,
    )

    cards = [
        ("第一步 · 词意修复（16 kHz）", "2 步双向填空把内容补清楚", C_NAVY,
         "• 不去纠结背景细碎音色，只专注于修复最关键的“语义编码”；\n• 每秒钟 50 个编码格子（共 4,096 种常用语义符号）；\n• 推理时只迭代 2 步就能把整句内容填齐。"),
        ("第二步 · 声学重建（24 kHz）", "8 步流匹配还原高清波形", C_RED,
         "• 拿修好的词意编码，搭配原始烂录音的音色特征做条件引导；\n• 只经过 8 步平滑变换，再交给冻结的 BigVGAN 声码器输出声音；\n• 从 16 kHz 顺便升级到更通透的 24 kHz 高清音质。"),
        ("端到端速度有多快？", "RTX 5090 快近 10 倍实时", C_NAVY,
         "• 处理 10 秒烂录音，大约只需要 1.04 秒（速度倍率 0.104，即 1 秒修 9.6 秒）；\n• 得益于“2 步 + 8 步”的极简设计，离线批处理非常轻松。"),
    ]
    cw = (CONTENT_W - 0.36) / 3
    for i, (t, sub, col, d) in enumerate(cards):
        cx = MARGIN_X + i * (cw + 0.18)
        add_rect(slide, cx, 5.02, cw, 1.38, fill=C_RED_PALE if col == C_RED else C_BG_LIGHT,
                 border=C_RED_MID if col == C_RED else C_BORDER, border_pt=0.8)
        add_rect(slide, cx, 5.02, cw, 0.055, fill=col, border=None)
        add_textbox(slide, cx + 0.16, 5.16, cw - 0.32, 0.24, text=t, font_size=9.5, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, cx + 0.16, 5.41, cw - 0.32, 0.20, text=sub, font_size=7.6, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, cx + 0.16, 5.65, cw - 0.32, 0.66, text=d, font_size=7.5, color=C_TEXT, line_spacing=1.22, margin=(0, 0, 0, 0))


def build_slide_06_stage1(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="第一步原理：揉合 Whisper 多层特征 + 给 70 亿底座挂轻量外挂",
        tldr="不浪费 Whisper 的中间听觉线索，也不重训整个 70 亿大模型，只挂 1.62 亿外挂参数就能学会“听音做填空”。",
        page_num=6,
        chapter_idx=1,
        takeaway="用“遮住再猜”的办法训练，推理时先填最有把握的词、再补最难的词，2 步就搞定整句修复。",
    )

    lx, lw = MARGIN_X, 6.25
    blocks = [
        ("1 · 揉合 Whisper large-v3 全部隐藏层", C_NAVY,
         "SenSE 只取编码器最后一层特征，容易丢掉底层发音细节；TIMUSE 给所有编码层配了一组自动学习的权重，把“声音细节 + 语义理解”全部揉在一起，再送给大模型看。"),
        ("2 · 冻住 70 亿底座，只挂 1.62 亿轻量外挂", C_RED,
         "预训练文本大模型 Dream-v0-Instruct-7B 全程冻住不动，只在所有线性层挂上轻量微调外挂（秩 64，仅占 1.62 亿可训练参数），再新装一套语音语义词表和输出头——省显存还不忘原本的语言常识！"),
        ("3 · 预留文字指令入口，方便未来扩展", C_NAVY,
         "输入端留好了一段可选文字指令槽位（类似告诉模型“请修复这段英语语音”），未来可以轻松拓展到多任务语音处理。"),
    ]
    by = 1.24
    for t, col, d in blocks:
        add_rect(slide, lx, by, lw, 1.38, fill=C_RED_PALE if col == C_RED else C_WHITE,
                 border=C_RED_MID if col == C_RED else C_BORDER, border_pt=0.8)
        add_rect(slide, lx, by, 0.06, 1.38, fill=col, border=None)
        add_textbox(slide, lx + 0.18, by + 0.14, lw - 0.34, 0.26, text=t, font_size=9.7, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, lx + 0.18, by + 0.46, lw - 0.34, 0.80, text=d, font_size=8.1, color=C_TEXT, line_spacing=1.28, margin=(0, 0, 0, 0))
        by += 1.50

    add_rect(slide, lx, 5.74, lw, 0.64, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.75)
    add_textbox(slide, lx + 0.18, 5.74, lw - 0.36, 0.64,
                text="为什么只用 1.62 亿参数就够强？因为 70 亿底座本来就已经“饱读诗书”，微调外挂只要教会它把 Whisper 听到的声音线索翻译成干净语义即可！",
                font_size=7.9, color=C_NAVY, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.22, margin=(0, 0, 0, 0))

    rx = lx + lw + 0.24
    rw = CONTENT_W - lw - 0.24
    add_rect(slide, rx, 1.24, rw, 5.14, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.8)
    add_rect(slide, rx, 1.24, rw, 0.36, fill=C_NAVY, border=None)
    add_textbox(slide, rx + 0.16, 1.24, rw - 0.32, 0.36, text="训练与推理怎么“做填空”？（大白话图解）",
                font_size=9.2, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    # Training box
    add_rect(slide, rx + 0.18, 1.76, rw - 0.36, 2.02, fill=C_WHITE, border=C_BORDER, border_pt=0.75)
    add_textbox(slide, rx + 0.32, 1.88, rw - 0.64, 0.24, text="训练时：故意遮住不同比例（15%～95%）",
                font_size=8.9, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    add_textbox(slide, rx + 0.32, 2.16, rw - 0.64, 1.50,
                text="• 混合两种遮法：既有零散挖空单个格子，也有整段挖空连续一片（专门练补全被噪音盖住的长词）；\n\n• 额外安排 10% 训练步数“全部遮空”，逼迫模型真正依赖输入录音特征和上下文从头还原；\n\n• 只对被遮住的格子算答对没答对，省心高效。",
                font_size=7.9, color=C_TEXT, line_spacing=1.28, margin=(0, 0, 0, 0))

    # Inference 2-step visual
    add_rect(slide, rx + 0.18, 3.94, rw - 0.36, 2.26, fill=C_RED_PALE, border=C_RED_MID, border_pt=0.8)
    add_textbox(slide, rx + 0.32, 4.08, rw - 0.64, 0.24, text="推理时：只要 2 步，由易到难填满整句",
                font_size=8.9, bold=True, color=C_RED_DARK, margin=(0, 0, 0, 0))

    inf_steps = [
        ("起点\n全空", "所有格子先\n全部盖住", C_MUTED),
        ("第 1 步\n填一半", "把最有把握的\n一半先定下来", C_NAVY),
        ("第 2 步\n全补齐", "借刚定好的词\n填满剩余难点", C_RED),
    ]
    iw = 1.46
    for i, (it, idesc, col) in enumerate(inf_steps):
        ix = rx + 0.32 + i * (iw + 0.38)
        add_rect(slide, ix, 4.48, iw, 1.12, fill=C_WHITE, border=col, border_pt=1.1, rounded=True)
        add_rect(slide, ix, 4.48, iw, 0.44, fill=col, border=None)
        add_textbox(slide, ix, 4.48, iw, 0.44, text=it, font_size=7.9, bold=True, color=C_WHITE,
                    align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.10, margin=(0, 0, 0, 0))
        add_textbox(slide, ix + 0.08, 4.98, iw - 0.16, 0.54, text=idesc, font_size=7.3, color=C_TEXT,
                    align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.18, margin=(0, 0, 0, 0))
        if i < 2:
            add_arrow_right(slide, ix + iw + 0.08, 4.96, 0.22, 0.14, C_RED if i == 1 else C_NAVY)

    add_textbox(slide, rx + 0.32, 5.74, rw - 0.64, 0.36,
                text="比传统从左到右逐个吐词快得多，还能靠“先填确定的词”帮“听不清的词”搭桥！",
                font_size=7.6, bold=True, color=C_RED_DARK, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))


def build_slide_07_stage2(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="第二步原理：“只引导词意、死锁原音色” + 先易后难训练课程",
        tldr="把普通引导改造成“保留原录音特征、只放大词意”，再配合均衡多语配比和先易后难训练，音色像本人又抗造。",
        page_num=7,
        chapter_idx=1,
        takeaway="好音色不是靠玄学——引导时别把原声音频特征扔掉，自然就能保住说话人本来的嗓音。",
    )

    lx, lw = MARGIN_X, 6.05
    add_rect(slide, lx, 1.24, lw, 5.14, fill=C_WHITE, border=C_BORDER, border_pt=0.8)
    add_rect(slide, lx, 1.24, lw, 0.36, fill=C_NAVY, border=None)
    add_textbox(slide, lx + 0.16, 1.24, lw - 0.32, 0.36, text="“只引导词意、不丢音色”到底巧在哪里？",
                font_size=9.2, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    add_rect(slide, lx + 0.18, 1.76, lw - 0.36, 1.28, fill=C_BG_GRAY, border=C_BORDER, border_pt=0.75)
    add_textbox(slide, lx + 0.34, 1.88, lw - 0.68, 0.24, text="✕ 传统引导做法（容易把声音修成陌生人）",
                font_size=8.8, bold=True, color=C_SUB, margin=(0, 0, 0, 0))
    add_textbox(slide, lx + 0.34, 2.16, lw - 0.68, 0.76,
                text="传统做法在对比“有条件”和“无条件”时，会把词意和原录音音色一起清零。结果放大信号时，连原说话人的嗓音特点也被一起扭曲变形，修完虽然清晰却“听着不像本人”。",
                font_size=7.9, color=C_TEXT, line_spacing=1.26, margin=(0, 0, 0, 0))

    add_rect(slide, lx + 0.18, 3.20, lw - 0.36, 1.76, fill=C_RED_PALE, border=C_RED_MID, border_pt=0.85)
    add_textbox(slide, lx + 0.34, 3.32, lw - 0.68, 0.24, text="✓ TIMUSE 巧招（空分支死死保留原录音音色）",
                font_size=8.9, bold=True, color=C_RED_DARK, margin=(0, 0, 0, 0))
    add_rect(slide, lx + 0.34, 3.64, lw - 0.68, 0.38, fill=C_WHITE, border=C_RED_MID, border_pt=0.7)
    add_textbox(slide, lx + 0.38, 3.64, lw - 0.76, 0.38,
                text="最终方向 =（带词意 + 原音色） + 0.5 ×［（带词意 + 原音色） − （无词意 + 原音色）］",
                font_size=7.4, bold=True, color=C_RED_DARK, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_textbox(slide, lx + 0.34, 4.12, lw - 0.68, 0.72,
                text="两边的“原音色”完全抵消不变！只把“清楚的词意”稳稳放大 0.5 倍——既吐字清楚干净，又牢牢锁住说话人的音色和语气细节。",
                font_size=7.9, color=C_TEXT, line_spacing=1.26, margin=(0, 0, 0, 0))

    add_rect(slide, lx + 0.18, 5.12, lw - 0.36, 1.06, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.75)
    add_textbox(slide, lx + 0.34, 5.24, lw - 0.68, 0.24, text="最后一步：8 步连续流匹配 + BigVGAN 声码器",
                font_size=8.6, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    add_textbox(slide, lx + 0.34, 5.52, lw - 0.68, 0.56,
                text="基于 SenSE 重建器微调，仅用 8 步就生成干净的 24 kHz 频谱图，再交给冻结的 BigVGAN 直接变成听感通透自然的人声波形。",
                font_size=7.9, color=C_TEXT, line_spacing=1.24, margin=(0, 0, 0, 0))

    rx = lx + lw + 0.24
    rw = CONTENT_W - lw - 0.24

    # Data ratio bar
    add_rect(slide, rx, 1.24, rw, 2.52, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.8)
    add_rect(slide, rx, 1.24, rw, 0.36, fill=C_NAVY, border=None)
    add_textbox(slide, rx + 0.16, 1.24, rw - 0.32, 0.36, text="训练数据怎么配？（故意不让大语库抢风头）",
                font_size=9.0, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    bar_x, bar_y, bar_w, bar_h = rx + 0.20, 1.82, rw - 0.40, 0.42
    w_en = bar_w * 0.667
    w_zh = bar_w * 0.111
    w_mls = bar_w - w_en - w_zh
    for bx, bw, col, lbl in [(bar_x, w_en, C_NAVY, "英语 66%"), (bar_x + w_en, w_zh, C_RED, "中 11%"), (bar_x + w_en + w_zh, w_mls, C_MUTED, "多语 22%")]:
        add_rect(slide, bx, bar_y, bw, bar_h, fill=col, border=None)
        add_textbox(slide, bx, bar_y, bw, bar_h, text=lbl, font_size=7.6, bold=True, color=C_WHITE,
                    align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    add_textbox(slide, rx + 0.20, 2.38, rw - 0.40, 1.24,
                text="• 英语约 900 小时：LibriTTS-R、DNS5、VCTK、SeniorTalk、EARS、ESD 等；\n• 中文约 62 小时：AISHELL-3（专门固定占 11%，防止被大语库淹没）；\n• 其他语种 MLS 约 6,000 小时：限流在 22%；\n• 加性噪声 378 小时（DNS5 / FSD50K / WHAM! / DEMAND / MusicCaps）+ 真实房间回声。",
                font_size=7.6, color=C_TEXT, line_spacing=1.28, margin=(0, 0, 0, 0))

    # 2-stage curriculum
    add_rect(slide, rx, 3.92, rw, 2.46, fill=C_WHITE, border=C_BORDER, border_pt=0.8)
    add_rect(slide, rx, 3.92, rw, 0.36, fill=C_RED, border=None)
    add_textbox(slide, rx + 0.16, 3.92, rw - 0.32, 0.36, text="先易后难两阶段“抗噪特训营”（最长 10 秒）",
                font_size=9.0, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    add_rect(slide, rx + 0.20, 4.46, (rw - 0.56) / 2, 1.72, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.75)
    add_textbox(slide, rx + 0.34, 4.58, (rw - 0.84) / 2, 0.24, text="阶段一 · 日常热身（5 万步）",
                font_size=8.6, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    add_textbox(slide, rx + 0.34, 4.88, (rw - 0.84) / 2, 1.18,
                text="先用均衡的日常噪声、混响、低采样、轻微破音、丢包和压缩失真打牢基础，让模型先学会“把声音修干净且不跑偏”。",
                font_size=7.7, color=C_TEXT, line_spacing=1.26, margin=(0, 0, 0, 0))

    add_rect(slide, rx + 0.36 + (rw - 0.56) / 2, 4.46, (rw - 0.56) / 2, 1.72, fill=C_RED_PALE, border=C_RED_MID, border_pt=0.75)
    add_textbox(slide, rx + 0.50 + (rw - 0.56) / 2, 4.58, (rw - 0.84) / 2, 0.24, text="阶段二 · 极限加练（10 万步）",
                font_size=8.6, bold=True, color=C_RED_DARK, margin=(0, 0, 0, 0))
    add_textbox(slide, rx + 0.50 + (rw - 0.56) / 2, 4.88, (rw - 0.84) / 2, 1.18,
                text="把学习步调放缓，大幅提高严重通信损毁与“多种烂音叠一起”的比例，专门锤炼极吵场景下的补全能力。",
                font_size=7.7, color=C_TEXT, line_spacing=1.26, margin=(0, 0, 0, 0))


def build_slide_08_exp1_urgent(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="实证一 · URGENT 2026 大考：离散修复 5 项第一，听感全场登顶",
        tldr="在国际权威评测 URGENT 2026 上，TIMUSE 的干净度、综合听感、自然度全榜第一，也诚实汇报与 UniPASE 的保真差距。",
        page_num=8,
        chapter_idx=2,
        takeaway="离散生成式修复第一次同时做到“全场最好听”和“字词高保真”，但极端保真上限仍略逊连续派冠军 UniPASE。",
    )

    add_image_fit(
        slide, FIG_DIR / "chart_urgent_tradeoff.png",
        MARGIN_X, 1.24, 6.72, 5.14,
        pad=0.05, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="图：右上角代表“又好听又不改错原话”。TIMUSE 稳占离散修复最前沿，自然度打分更是力压连续派冠军 UniPASE 拿下全场第 1。",
        caption_h=0.30, caption_size=7.0,
    )

    rx = MARGIN_X + 6.92
    rw = CONTENT_W - 6.92
    add_textbox(slide, rx, 1.24, rw, 0.24, text="URGENT 2026 各路线核心成绩表（越高越好）",
                font_size=8.6, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))

    headers = ["模型（路线）", "人声清晰", "背景干净", "听感总分", "自然度", "字词保真", "音色相似"]
    rows = [
        ["BSRNN-Flow（连续）", "3.268", "3.866", "2.931", "3.236", "78.91%", "0.694"],
        ["UniPASE（连续）", "3.443", "3.991", "3.134", "3.952", "86.85%", "0.720"],
        ["Sidon-v0.1（连续）", "3.351", "3.867", "3.051", "3.377", "76.33%", "0.507"],
        ["AnyEnhance（离散）", "3.162", "3.990", "2.877", "3.189", "53.51%", "0.451"],
        ["LLaSE-G1（离散）", "3.172", "3.841", "2.833", "3.068", "61.23%", "0.460"],
        ["UniSE（离散）", "3.508", "3.991", "3.196", "3.730", "59.22%", "0.508"],
        ["Metis-SE（离散）", "3.481", "3.979", "3.168", "3.901", "74.80%", "0.511"],
        ["SenSE（离散）", "3.382", "4.054", "3.133", "3.707", "80.46%", "0.592"],
        ["TIMUSE（本论文）", "3.477", "4.093", "3.225", "4.042", "80.61%", "0.640"],
    ]
    tbl_sh = slide.shapes.add_table(len(rows) + 1, 7, Inches(rx), Inches(1.52), Inches(rw), Inches(2.96))
    tbl = tbl_sh.table
    for ci, w in enumerate([1.56, 0.64, 0.64, 0.64, 0.62, 0.72, 0.633]):
        tbl.columns[ci].width = Inches(w)
    tbl.rows[0].height = Inches(0.32)
    for ci, h in enumerate(headers):
        style_table_cell(tbl.cell(0, ci), h, size=6.6, bold=True, color=C_WHITE, bg=C_NAVY,
                         align=PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER, border_hex="1F3A5F", pad_lr=0.02)
    for ri, rdata in enumerate(rows):
        tbl.rows[ri + 1].height = Inches(0.293)
        is_ours = (ri == 8)
        is_uni = (ri == 1)
        for ci, val in enumerate(rdata):
            style_table_cell(
                tbl.cell(ri + 1, ci), val, size=6.7,
                bold=is_ours or (is_uni and ci in (5, 6)),
                color=C_RED_DARK if is_ours else (C_NAVY if (is_uni and ci in (5, 6)) else C_TEXT),
                bg=C_RED_PALE if is_ours else (C_NAVY_PALE if is_uni else (C_BG_LIGHT if ri % 2 == 1 else C_WHITE)),
                align=PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER,
                border_hex="F6C8CA" if is_ours else "D9D9D9", pad_lr=0.02
            )

    add_rect(slide, rx, 4.64, rw, 1.74, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.8)
    add_textbox(slide, rx + 0.16, 4.76, rw - 0.32, 0.24, text="客观看榜：赢在哪里、差距在哪？",
                font_size=8.9, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    add_textbox(slide, rx + 0.16, 5.06, rw - 0.32, 1.20,
                text="• 赢在哪：背景干净度（4.093）、综合听感（3.225）、自然度（4.042）三项拿全场所有模型第 1；在离散修复组里 6 项指标赢下 5 项；\n• 诚实看差距：在“原话保真（80.61% vs 86.85%）”和“音色相似度（0.640 vs 0.720）”上仍略低于连续波形派冠军 UniPASE——这也是为什么工业界后面严禁把它直接拿去转写文字。",
                font_size=7.6, color=C_TEXT, line_spacing=1.28, margin=(0, 0, 0, 0))


def build_slide_09_exp2_ctrl(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="实证二 · 控变量公平对决：横扫两大评测全部 12 项第一",
        tldr="把训练数据、批量大小、训练步数（15 万步）全部拉平后，TIMUSE 在两个国际评测集上 12 项指标全胜。",
        page_num=9,
        chapter_idx=2,
        takeaway="不是靠堆更多数据作弊赢的——公平同台竞技时，TIMUSE 的方法本身就全面甩开老对手。",
    )

    add_image_fit(
        slide, FIG_DIR / "chart_controlled_comparison.png",
        MARGIN_X, 1.24, CONTENT_W, 3.16,
        pad=0.05, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="图：同一份训练数据与 15 万步预算下，TIMUSE（红柱）在 AATC 2025 与 URGENT 2026 的听感、保真率和音色相似度全部断层领先。",
        caption_h=0.28, caption_size=7.0,
    )

    add_textbox(slide, MARGIN_X, 4.50, CONTENT_W, 0.24, text="同配方公平对决明细表（每个基准 6 项指标，TIMUSE 合计 12 战 12 胜）",
                font_size=8.7, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))

    headers = ["模型", "AATC 人声", "AATC 干净", "AATC 听感", "AATC 自然", "AATC 保真", "AATC 音色", "URG 人声", "URG 干净", "URG 听感", "URG 自然", "URG 保真", "URG 音色"]
    rows = [
        ["AnyEnhance", "3.311", "4.069", "3.082", "3.696", "71.22%", "0.538", "3.287", "3.947", "2.990", "3.237", "63.31%", "0.463"],
        ["UDSE", "3.169", "4.001", "2.924", "3.300", "71.62%", "0.509", "3.036", "3.815", "2.738", "2.736", "61.71%", "0.428"],
        ["SenSE", "3.421", "4.067", "3.164", "3.961", "66.95%", "0.543", "3.392", "4.010", "3.128", "3.860", "74.81%", "0.523"],
        ["TIMUSE", "3.513", "4.148", "3.285", "4.216", "79.08%", "0.683", "3.477", "4.093", "3.225", "4.042", "80.61%", "0.640"],
        ["领先最强对手", "+0.092", "+0.079", "+0.121", "+0.255", "+7.46 点", "+0.140", "+0.085", "+0.083", "+0.097", "+0.182", "+5.80 点", "+0.117"],
    ]
    tbl_sh = slide.shapes.add_table(len(rows) + 1, 13, Inches(MARGIN_X), Inches(4.78), Inches(CONTENT_W), Inches(1.62))
    tbl = tbl_sh.table
    tbl.columns[0].width = Inches(1.26)
    for ci in range(1, 13):
        tbl.columns[ci].width = Inches((CONTENT_W - 1.26) / 12)
    tbl.rows[0].height = Inches(0.28)
    for ci, h in enumerate(headers):
        style_table_cell(tbl.cell(0, ci), h, size=6.5, bold=True, color=C_WHITE,
                         bg=C_RED_DARK if ci >= 7 else C_NAVY,
                         align=PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER, border_hex="FFFFFF", pad_lr=0.015)
    for ri, rdata in enumerate(rows):
        tbl.rows[ri + 1].height = Inches(0.268)
        is_t = (ri == 3)
        is_d = (ri == 4)
        for ci, val in enumerate(rdata):
            style_table_cell(
                tbl.cell(ri + 1, ci), val, size=6.7,
                bold=is_t or is_d or ci == 0,
                color=C_RED_DARK if is_t else (C_GREEN_TXT if is_d else C_TEXT),
                bg=C_RED_PALE if is_t else (C_GREEN_BG if is_d else (C_BG_LIGHT if ri % 2 == 1 else C_WHITE)),
                align=PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER,
                border_hex="F6C8CA" if is_t else "D9D9D9", pad_lr=0.015
            )


def build_slide_10_exp3_ablation(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="实证三 · 拆账消融：谁功劳最大？越烂的录音文本常识越管用",
        tldr="功劳排序一目了然：语义编码胜声学（+9.33 点）＞ 双向填空胜单向（+5.99 点）＞ 文本底座（+1.78 点）。",
        page_num=10,
        chapter_idx=2,
        takeaway="轻度噪音谁都能修，一旦遭遇重度损毁，预训练文本大模型带来的“猜词常识”优势会成倍放大。",
    )

    hw = (CONTENT_W - 0.24) / 2
    add_image_fit(
        slide, FIG_DIR / "chart_ablation_hierarchy.png",
        MARGIN_X, 1.24, hw, 3.66,
        pad=0.05, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="左图：严格锁死 1.62 亿同样参数量做拆账，换回声学特征暴跌最惨（−9.33 点），改回单向逐个猜次之（−5.99 点）。",
        caption_h=0.30, caption_size=6.9,
    )
    add_image_fit(
        slide, FIG_DIR / "fig2_cer_gains_severity.png",
        MARGIN_X + hw + 0.24, 1.24, hw, 3.66,
        pad=0.05, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="右图（论文原图大白话解读）：横轴越往右噪音/丢包/破音越惨，曲线往上翘代表“借了文本大模型常识”多救回的字词越多！",
        caption_h=0.30, caption_size=6.9,
    )

    tiers = [
        ("第一功臣 · +9.33 个百分点", "用语义编码，别用声学码本", C_RED,
         "如果把语义编码换回 WavTokenizer 声学编码，字词保真从 80.61% 暴跌到 71.28%，音色也掉到 0.497。第一步专心修语义实在太关键！"),
        ("第二功臣 · +5.99 个百分点", "双向做填空，别从左到右猜", C_NAVY,
         "同样不带文本初始化，双向填空拿到 78.83%，远远甩开从左到右逐个猜的 72.84%——因为前后文全看见才能救回前半句。"),
        ("第三功臣 · +1.78 个百分点", "文本底座在极烂录音最显神威", C_RED_DARK,
         "整体平均加 1.78 个百分点看似温和，但在高噪（−5 分贝）、低采样、高丢包、严重破音下，几乎是挽救整句话的关键稻草。"),
    ]
    tw = (CONTENT_W - 0.36) / 3
    for i, (tag, t, col, d) in enumerate(tiers):
        tx = MARGIN_X + i * (tw + 0.18)
        add_rect(slide, tx, 5.06, tw, 1.34, fill=C_RED_PALE if i == 0 else C_BG_LIGHT,
                 border=C_RED_MID if i == 0 else C_BORDER, border_pt=0.8)
        add_rect(slide, tx, 5.06, tw, 0.055, fill=col, border=None)
        add_textbox(slide, tx + 0.14, 5.20, tw - 0.28, 0.22, text=tag, font_size=8.6, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, tx + 0.14, 5.45, tw - 0.28, 0.22, text=t, font_size=8.8, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, tx + 0.14, 5.71, tw - 0.28, 0.60, text=d, font_size=7.4, color=C_TEXT, line_spacing=1.22, margin=(0, 0, 0, 0))


def build_slide_11_industrial(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="工业落地：思必驰瘦身成 Dream-GSR，严禁直转写杜绝乱编字",
        tldr="把 70 亿底座压缩成 1.62 亿轻量版，并且只借它当第三路“验音参考”，绝不让它直接输出最终文字。",
        page_num=11,
        chapter_idx=2,
        takeaway="把“负责写字的降噪器”和“负责验音的修复器”彻底隔离，既赚了极吵红利又零风险堵死了乱编幻觉。",
    )

    # 3-box decoupling pipeline
    nodes = [
        ("① 学术原版", "TIMUSE（70 亿底座）", ["Dream-v0-Instruct-7B + 外挂 1.62 亿", "问题：显存太大，直接转文字易脑补"], C_NAVY),
        ("② 工业瘦身", "Dream-GSR 轻量版", ["1.62 亿纯 PyTorch 打包，仅占 3.21 GB", "不依赖冷门插件，只管修极吵难句"], C_RED),
        ("③ 隔离上岗", "三路音频一起验音", ["0.35×原录音 + 0.40×NVIDIA RE-USE 降噪", "+ 0.25×Dream-GSR 修复（绝不直转写！）"], C_NAVY),
    ]
    nw, gap = 3.68, 0.66
    for i, (tag, t, lines, col) in enumerate(nodes):
        nx = MARGIN_X + i * (nw + gap)
        add_rect(slide, nx, 1.24, nw, 1.46, fill=C_RED_PALE if i == 1 else C_BG_LIGHT,
                 border=C_RED_MID if i == 1 else C_BORDER, border_pt=0.9, rounded=True)
        add_rect(slide, nx, 1.24, nw, 0.34, fill=col, border=None)
        add_textbox(slide, nx, 1.24, nw, 0.34, text=tag, font_size=8.8, bold=True, color=C_WHITE,
                    align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_textbox(slide, nx + 0.16, 1.68, nw - 0.32, 0.26, text=t, font_size=9.5, bold=True, color=col,
                    align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))
        tb_d = add_textbox(slide, nx + 0.14, 1.98, nw - 0.28, 0.60, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        for j, ln in enumerate(lines):
            add_rich_para(tb_d.text_frame, [(ln, 7.6, False, C_TEXT)], first=(j == 0),
                          align=PP_ALIGN.CENTER, line_spacing=1.22, space_after=2)
        if i < 2:
            add_arrow_right(slide, nx + nw + 0.17, 1.88, 0.32, 0.18, C_RED if i == 0 else C_NAVY)

    # Wrong vs Right comparison
    hw = (CONTENT_W - 0.24) / 2
    add_rect(slide, MARGIN_X, 2.94, hw, 1.92, fill=C_WHITE, border=C_BORDER, border_pt=0.8)
    add_rect(slide, MARGIN_X, 2.94, 0.06, 1.92, fill=C_MUTED, border=None)
    add_textbox(slide, MARGIN_X + 0.20, 3.08, hw - 0.36, 0.26, text="✕ 踩坑用法：把修好的音频直接拿去转文字",
                font_size=9.4, bold=True, color=C_SUB, margin=(0, 0, 0, 0))
    add_textbox(slide, MARGIN_X + 0.20, 3.42, hw - 0.36, 1.24,
                text="• 生成式修复本质上是在“根据语境重新合成”，字词保真上限（80.61%）仍低于连续派冠军；\n• 如果直接让识别模型听修复音频写字，修复模型一旦“顺嘴换了个词”，识别结果就跟着全错，而且事后很难发现。",
                font_size=8.2, color=C_TEXT, line_spacing=1.30, margin=(0, 0, 0, 0))

    add_rect(slide, MARGIN_X + hw + 0.24, 2.94, hw, 1.92, fill=C_GREEN_BG, border=C_GREEN_TXT, border_pt=0.8)
    add_rect(slide, MARGIN_X + hw + 0.24, 2.94, 0.06, 1.92, fill=C_GREEN_TXT, border=None)
    add_textbox(slide, MARGIN_X + hw + 0.44, 3.08, hw - 0.36, 0.26, text="✓ 聪明用法：只当极吵时的第三路“验音参考”",
                font_size=9.4, bold=True, color=C_GREEN_TXT, margin=(0, 0, 0, 0))
    add_textbox(slide, MARGIN_X + hw + 0.44, 3.42, hw - 0.36, 1.24,
                text="• 只在背景极吵（信噪比低于 5 分贝）且几个专家吵得不可开交时才启动 Dream-GSR；\n• 候选文字仍然来自原录音和常规降噪（NVIDIA RE-USE），Dream-GSR 只帮 Fun-CosyVoice3 多听一遍打分——有好处就采纳，乱编也绝不会被写进答案！",
                font_size=8.2, color=C_TEXT, line_spacing=1.30, margin=(0, 0, 0, 0))

    kpis = [
        ("3.21 GB", "瘦身后仅占小显存", "纯 PyTorch 独立打包免冷门依赖", C_NAVY),
        ("6.26% → 6.24%", "强噪声再降错", "错误词从 1,161 压到 1,158 个", C_RED),
        ("净少错 7 词", "大规模语音集零副作用", "没有引入任何额外乱编幻觉", C_NAVY),
        ("0.00 秒", "干净语音额外耗时", "达不到极吵门槛绝不启动", C_RED),
    ]
    kw = (CONTENT_W - 0.45) / 4
    for i, (val, lab, sub, col) in enumerate(kpis):
        kx = MARGIN_X + i * (kw + 0.15)
        add_rect(slide, kx, 5.10, kw, 1.28, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.75)
        add_rect(slide, kx, 5.10, kw, 0.05, fill=col, border=None)
        add_textbox(slide, kx + 0.12, 5.28, kw - 0.24, 0.34, text=val, font_size=14.4, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, kx + 0.12, 5.68, kw - 0.24, 0.24, text=lab, font_size=8.5, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, kx + 0.12, 5.96, kw - 0.24, 0.24, text=sub, font_size=7.3, color=C_SUB, margin=(0, 0, 0, 0))


def build_slide_12_roadmap(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="局限与落地路线：坦诚看三个边界，分三阶段稳步用起来",
        tldr="TIMUSE 原版显存大且非实时，最适合先用在离线音视频修复和极吵验音辅助，再逐步演进统一模型。",
        page_num=12,
        chapter_idx=2,
        takeaway="真正值钱的不只是又好听的模型，而是“用文本常识拯救烂声音 + 隔离防幻觉”这一整套工程思路。",
    )

    lx, lw = MARGIN_X, 5.55
    add_rect(slide, lx, 1.24, lw, 5.14, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.8)
    add_rect(slide, lx, 1.24, lw, 0.36, fill=C_RED, border=None)
    add_textbox(slide, lx + 0.16, 1.24, lw - 0.32, 0.36, text="上线前必须看清的 3 个客观局限",
                font_size=9.2, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    limits = [
        ("1", "70 亿大底座显存开销高",
         "原版冻住了 70 亿参数底座，个人电脑和线上高并发直接跑太吃力；想省钱上线，需要像思必驰一样蒸馏瘦身成 1.62 亿级别的小模型。"),
        ("2", "最长 10 秒整句处理，非实时通话",
         "双向填空天生需要等一整句话说完才能看后文，没法直接用在毫秒级延迟的实时电话或现场同传里，更适合离线或异步精修。"),
        ("3", "字词保真上限略低于连续派冠军",
         "受限于语义词表压缩上限，它的字词保真（80.61%）和音色相似（0.640）仍略低于连续波形派最强 UniPASE（86.85% / 0.720），所以绝对不能直接拿去当唯一转写输入。"),
    ]
    for i, (num, t, d) in enumerate(limits):
        ly = 1.78 + i * 1.48
        add_rect(slide, lx + 0.16, ly, lw - 0.32, 1.32, fill=C_WHITE, border=C_RED_MID, border_pt=0.75)
        add_rect(slide, lx + 0.16, ly, 0.055, 1.32, fill=C_RED, border=None)
        add_badge(slide, lx + 0.30, ly + 0.22, num, size=0.26, bg=C_RED, font_size=8.8)
        add_textbox(slide, lx + 0.66, ly + 0.19, lw - 0.94, 0.26, text=t, font_size=9.2, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, lx + 0.66, ly + 0.52, lw - 0.94, 0.68, text=d, font_size=7.9, color=C_TEXT, line_spacing=1.26, margin=(0, 0, 0, 0))

    rx = lx + lw + 0.24
    rw = CONTENT_W - lw - 0.24
    add_rect(slide, rx, 1.24, rw, 5.14, fill=C_WHITE, border=C_BORDER, border_pt=0.8)
    add_rect(slide, rx, 1.24, rw, 0.36, fill=C_NAVY, border=None)
    add_textbox(slide, rx + 0.16, 1.24, rw - 0.32, 0.36, text="我们自研团队的三阶段稳步演进路线",
                font_size=9.2, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    phases = [
        ("第一阶段 · 0 到 2 个月", "先做离线音视频清晰化修复", C_RED, [
            "适合场景：老录音翻新、播客去噪、取证音频增强等不要求实时的业务。",
            "验收重点：主观听感好不好听、说话人像不像本人（背景干净度与自然度）。",
        ]),
        ("第二阶段 · 2 到 4 个月", "瘦身接入语音识别“只做验音参考”", C_NAVY, [
            "适合场景：搭配自家语音识别系统，只对信噪比低于 5 分贝的极吵难句开启。",
            "验收重点：绝不直接出字，确保干净录音零额外耗时且极吵错率稳步下降。",
        ]),
        ("第三阶段 · 4 到 6 个月", "激活指令入口，做统一语音修复底座", C_NAVY, [
            "适合场景：利用预留的文字指令槽位，一个模型搞定去噪、去回声、人声提取。",
            "验收重点：把多种语音修复任务合并成单套轻量模型，大幅降低维护成本。",
        ]),
    ]
    for i, (tag, ptitle, col, bullets) in enumerate(phases):
        py = 1.76 + i * 1.50
        add_rect(slide, rx + 0.16, py, rw - 0.32, 1.36, fill=C_RED_PALE if i == 0 else C_BG_LIGHT,
                 border=C_RED_MID if i == 0 else C_BORDER, border_pt=0.8)
        add_rect(slide, rx + 0.16, py, 0.06, 1.36, fill=col, border=None)
        add_pill(slide, rx + 0.30, py + 0.14, 1.56, 0.24, tag, fg=C_WHITE, bg=col, border=col, font_size=6.9)
        add_textbox(slide, rx + 1.96, py + 0.12, rw - 2.24, 0.26, text=ptitle, font_size=9.5, bold=True, color=C_BLACK, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        tb = add_textbox(slide, rx + 0.30, py + 0.48, rw - 0.58, 0.80, margin=(0, 0, 0, 0))
        for j, b in enumerate(bullets):
            lead, rest = b.split("：", 1)
            add_rich_para(tb.text_frame, [(f"▸ {lead}：", 8.0, True, col), (rest, 7.9, False, C_TEXT)],
                          first=(j == 0), line_spacing=1.24, space_after=5)


def main() -> None:
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    builders = [
        build_slide_01_cover,
        build_slide_02_overview,
        build_slide_03_motivation,
        build_slide_04_paradigms,
        build_slide_05_overview_arch,
        build_slide_06_stage1,
        build_slide_07_stage2,
        build_slide_08_exp1_urgent,
        build_slide_09_exp2_ctrl,
        build_slide_10_exp3_ablation,
        build_slide_11_industrial,
        build_slide_12_roadmap,
    ]
    for fn in builders:
        fn(prs)
    prs.save(str(OUT_PPTX))
    print(f"[OK] Built {OUT_PPTX} ({len(prs.slides)} slides, {OUT_PPTX.stat().st_size // 1024} KB)")


if __name__ == "__main__":
    main()
