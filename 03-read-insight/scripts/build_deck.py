#!/usr/bin/env python3
"""Build a 12-slide plain-Chinese Huawei-style PPTX for READ Paper Insight.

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
OUT_PPTX = BASE_DIR / "READ_论文深度洞察.pptx"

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
FOOTER_DEFAULT = "数据来源：READ 论文（Interspeech 2026，上海交通大学 X-LANCE 实验室，arXiv:2606.04680）及思必驰公开技术报告"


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
                text="语音论文通俗洞察 · 大白话精简版（Interspeech 2026）",
                font_size=10.3, bold=True, color=C_RED, margin=(0, 0, 0, 0))

    tb = add_textbox(slide, 0.72, 1.30, 6.45, 1.66, margin=(0, 0, 0, 0))
    add_rich_para(tb.text_frame, [("READ 论文深度洞察", 30.0, True, C_BLACK)],
                  first=True, line_spacing=1.14, space_after=6)
    add_rich_para(tb.text_frame, [("请语音合成模型“照着候选字读一遍”\n没标准答案也能精准抓错词", 19.0, True, C_BLACK)],
                  line_spacing=1.32, space_after=0)

    add_rect(slide, 0.72, 3.04, 1.70, 0.055, fill=C_RED, border=None)

    add_rect(slide, 0.72, 3.28, 6.32, 1.48, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.85)
    add_rect(slide, 0.72, 3.28, 0.075, 1.48, fill=C_NAVY, border=None)
    add_textbox(slide, 0.94, 3.38, 5.8, 0.24, text="这篇论文讲什么（一眼看懂）",
                font_size=9.6, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    add_textbox(slide, 0.94, 3.66, 5.90, 0.98,
                text="语音识别线上没有标准答案，怎么判断哪个结果对？READ 的脑洞特别直观：拿一个现成冻结的语音合成模型 CosyVoice2，假装照着候选文字去读原录音，哪一秒读得别扭、尖峰飙高，就说明那儿的字识别错了！不用额外训练，也不依赖人工标注。",
                font_size=8.9, color=C_TEXT, line_spacing=1.32, margin=(0, 0, 0, 0))

    cards = [
        ("免训练直接用", "现成冻结 CosyVoice2 就能跑"),
        ("最高少错 21.46%", "单模型前 5 候选 8 集全胜"),
        ("极吵相关度 0.85", "越吵闹的环境反而抓得越准"),
    ]
    cw, gap = 2.02, 0.13
    for i, (k, v) in enumerate(cards):
        cx = 0.72 + i * (cw + gap)
        add_rect(slide, cx, 5.04, cw, 0.86, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.75)
        add_rect(slide, cx, 5.04, cw, 0.05, fill=C_RED if i == 1 else C_NAVY, border=None)
        add_textbox(slide, cx + 0.10, 5.20, cw - 0.20, 0.30, text=k, font_size=10.5, bold=True,
                    color=C_RED_DARK if i == 1 else C_NAVY, margin=(0, 0, 0, 0))
        add_textbox(slide, cx + 0.10, 5.54, cw - 0.20, 0.24, text=v, font_size=7.2, color=C_SUB, margin=(0, 0, 0, 0))

    add_image_fit(slide, FIG_DIR / "cover_read_visual.png", 7.35, 1.15, 5.45, 4.75,
                  pad=0.06, frame_border=C_BORDER, frame_fill=C_WHITE)

    add_rect(slide, 0.72, 6.72, 11.89, 0.015, fill=C_BORDER, border=None)
    add_textbox(slide, 0.72, 6.84, 9.6, 0.28,
                text="汇报版 · 原生可编辑 · 共 12 页 · 无演讲稿（上海交通大学 X-LANCE 实验室 · arXiv:2606.04680 · 通俗中文讲解）",
                font_size=8.0, color=C_MUTED, margin=(0, 0, 0, 0))
    add_textbox(slide, 11.0, 6.84, 1.61, 0.28, text="2026 年 12 月",
                font_size=8.0, color=C_MUTED, align=PP_ALIGN.RIGHT, margin=(0, 0, 0, 0))


def build_slide_02_overview(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="全篇导读：三步看懂“反向听音校验”为什么能抓错词",
        tldr="只讲三件事：老方法为什么失灵、READ 怎么靠合成模型反查原声、效果有多猛以及思必驰怎么落地。",
        page_num=2,
        takeaway="好答案不仅要句子通顺，照着它还得能高概率还原出真实原声——这就是 READ 最聪明的直觉。",
    )

    add_rect(slide, MARGIN_X, 1.24, CONTENT_W, 1.08, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.8)
    add_rect(slide, MARGIN_X, 1.24, 0.075, 1.08, fill=C_RED, border=None)
    add_textbox(slide, MARGIN_X + 0.22, 1.34, 2.6, 0.24, text="用一句话讲完这篇论文",
                font_size=9.5, bold=True, color=C_RED_DARK, margin=(0, 0, 0, 0))
    tb = add_textbox(slide, MARGIN_X + 0.22, 1.62, CONTENT_W - 0.44, 0.60, margin=(0, 0, 0, 0))
    add_rich_para(tb.text_frame, [
        ("传统纠错只管", 11.0, False, C_TEXT),
        ("“这句话通不通顺”", 11.0, True, C_NAVY),
        ("，不管读音像不像；READ 反其道而行，借现成冻结的 ", 11.0, False, C_TEXT),
        ("CosyVoice2 语音合成模型", 11.0, True, C_RED),
        (" 照着候选文字去核对原录音，", 11.0, False, C_TEXT),
        ("哪一帧违和度飙高就抓出哪儿的错词", 11.0, True, C_NAVY),
        ("，一举救活了嘈杂和中英混语场景。", 11.0, False, C_TEXT),
    ], first=True, line_spacing=1.30, space_after=0)

    chapters = [
        ("01", "痛点与思路", "第 3–4 页", C_NAVY, [
            "模型爱盲目自信，纯文本纠错又听不见声音",
            "吵闹或混语下，传统投票法会被弱队友拖垮",
            "用大白话讲清“顺口”和“贴合原声”两件事",
            "对比五种无参考评估路线，看清 READ 的位置",
        ]),
        ("02", "原理怎么用", "第 5–7 页", C_RED, [
            "冻结 CosyVoice2 逐帧算“违和度”曲线",
            "靠模型内部注意力路线图把尖峰贴回具体字",
            "整句挑优、争议片段拼接、联合传统投票法",
            "给主力模型 0.95 微偏置，防止声学单边跑偏",
        ]),
        ("03", "效果与落地", "第 8–12 页", C_NAVY, [
            "越吵越灵：相关度一路升到 0.8539",
            "Whisper large-v3 前 5 候选 8 集全赢",
            "0 分贝极吵下全线逆转传统投票法崩盘",
            "思必驰如何同时用在训练奖励与推理打分",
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
        ("−21.46%", "单模型重排最高降错", "SPGISpeech 从 4.24% 降到 3.33%", C_RED),
        ("8.22% vs 20.84%", "中英混语 TALCS 对比", "彻底拯救传统投票法崩盘", C_NAVY),
        ("4.87% vs 11.53%", "0 分贝极吵对比", "LibriSpeech 远胜传统投票法", C_RED),
        ("超过 98%", "拼接片段更贴合原声", "每段合并结果都同步更像原声", C_NAVY),
    ]
    kw = (CONTENT_W - 0.45) / 4
    for i, (val, lab, sub, col) in enumerate(kpis):
        kx = MARGIN_X + i * (kw + 0.15)
        add_rect(slide, kx, 5.22, kw, 1.14, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.75)
        add_textbox(slide, kx + 0.12, 5.34, kw - 0.24, 0.36, text=val, font_size=14.6, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, kx + 0.12, 5.75, kw - 0.24, 0.24, text=lab, font_size=8.6, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, kx + 0.12, 6.02, kw - 0.24, 0.24, text=sub, font_size=7.4, color=C_SUB, margin=(0, 0, 0, 0))


def build_slide_03_motivation(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="传统痛点：没有标准答案时，老方法为什么总在吵闹和混语翻车？",
        tldr="识别模型爱瞎自信、语言模型听不见发音、传统投票法一遇弱队友或强噪声就被拖崩。",
        page_num=3,
        chapter_idx=0,
        takeaway="问题不在候选答案里没有正确答案，而是老方法“只看字、不听声”，根本挑不出来。",
    )

    lx, lw = MARGIN_X, 5.45
    add_rect(slide, lx, 1.24, lw, 5.14, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.8)
    add_rect(slide, lx, 1.24, lw, 0.36, fill=C_NAVY, border=None)
    add_textbox(slide, lx + 0.16, 1.24, lw - 0.32, 0.36, text="触目惊心的真实翻车案例（论文实测）",
                font_size=9.2, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    cases = [
        ("案例 1：中英混语 TALCS（干净录音也崩！）", C_RED,
         "最强单模型（Qwen2.5-Omni）错率仅 9.21%\n传统投票法一融合，反而飙到 20.84%（翻倍恶化）！"),
        ("案例 2：0 分贝极吵 LibriSpeech-clean", C_RED,
         "最强单模型错率 6.81%\n传统投票法直接崩到 11.53%（被最差模型带偏）！"),
        ("案例 3：前 5 候选其实早有更好答案！", C_NAVY,
         "Whisper large-v3 默认第一候选 vs 候选池里最好答案：\n• SPGISpeech：4.24% → 2.15%（差近一倍）\n• SWBD 对话：15.02% → 10.51%（差 4.5 个点）\n• TALCS 混语：18.94% → 13.07%（差 5.9 个点）"),
    ]
    cy = 1.76
    chs = [1.14, 1.14, 1.56]
    for (ct, col, cd), ch in zip(cases, chs):
        add_rect(slide, lx + 0.18, cy, lw - 0.36, ch, fill=C_WHITE, border=C_RED_MID if col == C_RED else C_BORDER, border_pt=0.8)
        add_rect(slide, lx + 0.18, cy, 0.06, ch, fill=col, border=None)
        add_textbox(slide, lx + 0.34, cy + 0.12, lw - 0.64, 0.24, text=ct, font_size=8.7, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, lx + 0.34, cy + 0.42, lw - 0.64, ch - 0.50, text=cd, font_size=7.9, color=C_TEXT, line_spacing=1.30, margin=(0, 0, 0, 0))
        cy += ch + 0.14

    add_rect(slide, lx + 0.18, 5.88, lw - 0.36, 0.36, fill=C_RED_PALE, border=C_RED_MID, border_pt=0.6)
    add_textbox(slide, lx + 0.28, 5.88, lw - 0.56, 0.36,
                text="结论：正确答案往往就在前 5 候选里，缺的是一位真正“会听音”的裁判！",
                font_size=7.8, bold=True, color=C_RED_DARK, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    rx = lx + lw + 0.24
    rw = CONTENT_W - lw - 0.24
    challs = [
        ("1", "识别模型爱“盲目自信”", C_NAVY,
         "很多识别模型就算把词听错了，给自己打的把握分依然很高。尤其是换了口音或背景吵起来的时候，这种虚假自信特别误导人。"),
        ("2", "纯文字打分“听不见发音”", C_RED,
         "用语言模型给候选句子打分，它只看句子顺不顺口。遇到“语句通顺但跟原录音读音完全不一样”的脑补幻觉，语言模型根本发现不了。"),
        ("3", "专门训练评估器成本高、泛化差", C_NAVY,
         "传统质量预测模型必须靠大量“标好错在哪”的数据去专门训练，一旦换了识别模型架构或新噪声场景，效果就容易掉链子，也定位不到具体错字。"),
        ("4", "传统投票法怕“强弱悬殊 + 强噪声”", C_RED,
         "传统投票法假设每个模型实力差不多。遇到中英混语或极吵环境，只要有一两个弱模型胡言乱语，投票结果就会被硬生生拉下水。"),
    ]
    for i, (num, t, col, d) in enumerate(challs):
        yy = 1.24 + i * 1.32
        add_rect(slide, rx, yy, rw, 1.18, fill=C_RED_PALE if col == C_RED else C_WHITE,
                 border=C_RED_MID if col == C_RED else C_BORDER, border_pt=0.8)
        add_rect(slide, rx, yy, 0.06, 1.18, fill=col, border=None)
        add_badge(slide, rx + 0.18, yy + 0.18, num, size=0.27, bg=col, font_size=9.0)
        add_textbox(slide, rx + 0.54, yy + 0.16, rw - 0.70, 0.26, text=t, font_size=9.7, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, rx + 0.54, yy + 0.48, rw - 0.70, 0.60, text=d, font_size=8.0, color=C_TEXT, line_spacing=1.25, margin=(0, 0, 0, 0))


def build_slide_04_taxonomy(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="范式转向：从“猜字顺不顺”转向“反向读一遍查原声”",
        tldr="老方法只查“这句话合不合语法”，READ 补上了最关键的另一半——“照着这句话能不能读出原声”。",
        page_num=4,
        chapter_idx=0,
        takeaway="把现成的语音合成模型反过来当“听音验错器”，免训练、免标准答案、还能精准定位错词。",
    )

    lx, lw = MARGIN_X, 5.45
    add_image_fit(
        slide, FIG_DIR / "fig1_taxonomy.png",
        lx, 1.24, lw, 3.82,
        pad=0.06, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="论文原图大白话解读：左侧需要人工标准答案，右侧不需要标准答案——READ 是全新的“反向生成核对原声”分支。",
        caption_h=0.30, caption_size=7.0,
    )

    add_rect(slide, lx, 5.20, lw, 1.20, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.8)
    add_textbox(slide, lx + 0.16, 5.30, lw - 0.32, 0.24, text="用大白话理解背后的数学直觉（两项都要好）",
                font_size=8.8, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    add_rect(slide, lx + 0.16, 5.60, lw - 0.32, 0.34, fill=C_WHITE, border=C_NAVY_BORDER, border_pt=0.6)
    add_textbox(slide, lx + 0.20, 5.60, lw - 0.40, 0.34,
                text="好识别结果  =  “句子本身合情合理”  ×  “照着读能还原出原录音”",
                font_size=8.1, bold=True, color=C_RED_DARK, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_textbox(slide, lx + 0.16, 6.00, lw - 0.32, 0.32,
                text="以前大家只盯着左半边拼命加语言模型，却把右半边“原声核对”给丢了。",
                font_size=7.5, color=C_SUB, margin=(0, 0, 0, 0))

    rx = lx + lw + 0.24
    rw = CONTENT_W - lw - 0.24
    add_textbox(slide, rx, 1.24, rw, 0.24, text="五类语音识别评估方法通俗对比表",
                font_size=9.1, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))

    headers = ["评估方法", "要标准答案吗", "真看原声吗", "要重训吗", "能定位到词吗", "核心局限 / 优势"]
    rows = [
        ["常规词错率对比", "必须有", "不看", "不用", "能（对答案）", "线上没有人工真值，没法用"],
        ["模型自带把握分", "不用", "间接看", "不用", "能（按词元）", "模型常瞎自信，换架构失准"],
        ["纯文字语言打分", "不用", "完全不看", "不用", "能（按词）", "对“通顺但读音错”完全失明"],
        ["有监督错率预测", "不用（训练要）", "看", "必须重训", "多数不能", "怕换新场景，依赖错标数据"],
        ["READ（本论文）", "不用！", "严格核对！", "免训练！", "能！（逐帧级）", "不挑识别模型，越吵越准"],
    ]
    tbl_sh = slide.shapes.add_table(len(rows) + 1, 6, Inches(rx), Inches(1.52), Inches(rw), Inches(2.90))
    tbl = tbl_sh.table
    for ci, w in enumerate([1.36, 0.90, 0.80, 0.72, 0.95, 1.953]):
        tbl.columns[ci].width = Inches(w)
    tbl.rows[0].height = Inches(0.36)
    for ci, h in enumerate(headers):
        style_table_cell(tbl.cell(0, ci), h, size=7.2, bold=True, color=C_WHITE, bg=C_NAVY,
                         align=PP_ALIGN.LEFT if ci in (0, 5) else PP_ALIGN.CENTER, border_hex="1F3A5F", pad_lr=0.03)
    for ri, rdata in enumerate(rows):
        tbl.rows[ri + 1].height = Inches(0.508)
        is_ours = (ri == 4)
        for ci, val in enumerate(rdata):
            style_table_cell(
                tbl.cell(ri + 1, ci), val, size=7.2,
                bold=(ci == 0) or (is_ours and ci in (1, 2, 3, 4)),
                color=C_RED_DARK if (is_ours and ci in (0, 1, 2, 3, 4)) else C_TEXT,
                bg=C_RED_PALE if is_ours else (C_BG_LIGHT if ri % 2 == 1 else C_WHITE),
                align=PP_ALIGN.LEFT if ci in (0, 5) else PP_ALIGN.CENTER,
                border_hex="F6C8CA" if is_ours else "D9D9D9", pad_lr=0.03
            )

    notes = [
        ("为什么直接用语音合成模型？", C_NAVY,
         "一个合格的语音合成模型平时干的就是“看字读音”。反过来喂给它一段真录音和一段候选字，它只要逐帧检查“按这行字我有多大概率能吐出这段真声音”，概率越低，说明候选字越离谱！"),
        ("为什么不直接让它重读再比波形？", C_RED,
         "重读生成的新声音受语速、停顿、嗓音影响太大，直接比波形肯定错位。READ 巧妙在“逐帧核对条件概率”——就像老师拿标准录音按着学生写的字一行行检查，严丝合缝不会跑偏。"),
    ]
    ny = 4.58
    for t, col, d in notes:
        add_rect(slide, rx, ny, rw, 0.84, fill=C_RED_PALE if col == C_RED else C_BG_LIGHT,
                 border=C_RED_MID if col == C_RED else C_BORDER, border_pt=0.75)
        add_rect(slide, rx, ny, 0.055, 0.84, fill=col, border=None)
        add_textbox(slide, rx + 0.14, ny + 0.08, rw - 0.26, 0.22, text=t, font_size=8.6, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, rx + 0.14, ny + 0.34, rw - 0.26, 0.44, text=d, font_size=7.4, color=C_TEXT, line_spacing=1.20, margin=(0, 0, 0, 0))
        ny += 0.94


def build_slide_05_principle(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="原理一步看懂：让冻结的 CosyVoice2 逐帧核对，读不像就亮红灯",
        tldr="把候选文字和真实原声一起喂进冻结的 CosyVoice2，它每一帧输出一个“违和度”分数，分越高越可疑。",
        page_num=5,
        chapter_idx=1,
        takeaway="一分训练都没做，只靠把现成语音合成模型“倒过来检查概率”，就得到了一条精准到帧的报警曲线。",
    )

    # Top native plain-language pipeline diagram
    add_rect(slide, MARGIN_X, 1.24, CONTENT_W, 2.38, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.8)
    add_textbox(slide, MARGIN_X + 0.20, 1.35, 8.0, 0.26, text="READ 工作三步走（免训练，喂进去就出报警曲线）",
                font_size=9.5, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))

    boxes = [
        ("① 准备两样输入", "候选识别文字  +  真实原录音", "文字来自任意识别模型；\n原录音先转成离散语音片段", C_NAVY),
        ("② 冻结 CosyVoice2 核对", "照着文字逐帧问“像不像原声”", "不修改合成模型任何权重；\n逐帧算出实际声音出现的概率", C_RED),
        ("③ 算出“违和度”曲线", "概率越低 → 违和度分数越高", "整句求和就是句子总违和度；\n哪里突然冒尖峰哪里就疑似出错", C_NAVY),
    ]
    bw, gap = 3.56, 0.62
    for i, (bt, bs, bd, col) in enumerate(boxes):
        bx = MARGIN_X + 0.22 + i * (bw + gap)
        add_rect(slide, bx, 1.74, bw, 1.26, fill=C_WHITE, border=col, border_pt=1.2, rounded=True)
        add_rect(slide, bx, 1.74, bw, 0.34, fill=col, border=None)
        add_textbox(slide, bx, 1.74, bw, 0.34, text=bt, font_size=9.0, bold=True, color=C_WHITE,
                    align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_textbox(slide, bx + 0.14, 2.18, bw - 0.28, 0.26, text=bs, font_size=8.6, bold=True, color=col,
                    align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))
        add_textbox(slide, bx + 0.14, 2.48, bw - 0.28, 0.44, text=bd, font_size=7.6, color=C_TEXT,
                    align=PP_ALIGN.CENTER, line_spacing=1.22, margin=(0, 0, 0, 0))
        if i < 2:
            add_arrow_right(slide, bx + bw + 0.16, 2.27, 0.30, 0.20, C_RED if i == 0 else C_NAVY)

    add_rect(slide, MARGIN_X + 0.22, 3.12, CONTENT_W - 0.44, 0.36, fill=C_WHITE, border=C_NAVY_BORDER, border_pt=0.6)
    add_textbox(slide, MARGIN_X + 0.36, 3.12, CONTENT_W - 0.72, 0.36,
                text="通俗算分公式：某帧违和度 = −对数（按候选文字预测出该帧真声音的概率）  |  全句总违和度 = 所有帧加起来（数字越小越可信！）",
                font_size=8.2, bold=True, color=C_NAVY, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    # Bottom 4 key feature cards + why CosyVoice2
    feats = [
        ("不用标准答案", "零人工标注成本", "完全不碰参考文字，线上真实录音直接就能打分筛选", C_NAVY),
        ("精确到每一帧", "哪秒错哪秒亮灯", "不像笼统打总分，它能画出整段音频的异常尖峰曲线", C_RED),
        ("不挑识别模型", "即插即用真通用", "不管候选来自 Whisper、Qwen 还是其他模型都能一视同仁", C_NAVY),
        ("噪音越大越灵", "专治难听录音", "越是嘈杂容易错的地方，正确与错误候选的差距越明显", C_RED),
    ]
    fw = (CONTENT_W - 0.45) / 4
    for i, (t, s, d, col) in enumerate(feats):
        fx = MARGIN_X + i * (fw + 0.15)
        add_rect(slide, fx, 3.80, fw, 1.46, fill=C_RED_PALE if col == C_RED else C_WHITE,
                 border=C_RED_MID if col == C_RED else C_BORDER, border_pt=0.8)
        add_rect(slide, fx, 3.80, fw, 0.055, fill=col, border=None)
        add_textbox(slide, fx + 0.16, 4.00, fw - 0.32, 0.28, text=t, font_size=10.6, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, fx + 0.16, 4.32, fw - 0.32, 0.24, text=s, font_size=8.4, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, fx + 0.16, 4.60, fw - 0.32, 0.56, text=d, font_size=7.7, color=C_TEXT, line_spacing=1.24, margin=(0, 0, 0, 0))

    add_rect(slide, MARGIN_X, 5.42, CONTENT_W, 0.96, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.75)
    add_rect(slide, MARGIN_X, 5.42, 0.065, 0.96, fill=C_NAVY, border=None)
    add_textbox(slide, MARGIN_X + 0.20, 5.52, CONTENT_W - 0.36, 0.24, text="为什么专门挑 CosyVoice2 当“听音裁判”？",
                font_size=9.1, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    add_textbox(slide, MARGIN_X + 0.20, 5.80, CONTENT_W - 0.36, 0.46,
                text="因为 CosyVoice2 使用的是“抓重点词意”的离散语音编码，天生把注意力放在“说了什么字”而不是背景细碎杂音上——这让它在吵闹环境里依然死死盯住发音对不对，而且中英文混语原生支持，拿来即用。",
                font_size=8.2, color=C_TEXT, line_spacing=1.24, margin=(0, 0, 0, 0))


def build_slide_06_localization(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="定位错词：借模型自带的“注意力路线图”，把尖峰贴回具体字",
        tldr="不用额外装对齐插件，直接读合成模型内部的注意力图就能找到哪个词读得最别扭，一眼揪出漏词和错词。",
        page_num=6,
        chapter_idx=1,
        takeaway="哪里出错哪里亮尖峰——READ 不只是给整句打分，更像声学界的“错字荧光笔”。",
    )

    lx, lw = MARGIN_X, 5.05
    steps = [
        ("第 1 步 · 借用自带的“注意力路线图”", C_NAVY,
         "CosyVoice2 在核对文字和声音时，内部本来就记着“这一秒声音主要盯着哪个字”的权重表，直接取出来就行，不需要任何额外计算。"),
        ("第 2 步 · 画一条只往前走的对齐线", C_RED,
         "因为人说话总是有先后顺序的，用简单的动态规划方法找一条“从头到尾只往前、不倒退”的最佳路线，把每一帧声音稳稳挂到对应文字上。"),
        ("第 3 步 · 按词或按片段把违和度加起来", C_NAVY,
         "想知道某一个词或某一段话听起来靠不靠谱，只要把挂在这个词下面的所有帧违和度加起来——分越高，出错概率越大。"),
    ]
    sy = 1.24
    for t, col, d in steps:
        add_rect(slide, lx, sy, lw, 1.24, fill=C_RED_PALE if col == C_RED else C_WHITE,
                 border=C_RED_MID if col == C_RED else C_BORDER, border_pt=0.8)
        add_rect(slide, lx, sy, 0.06, 1.24, fill=col, border=None)
        add_textbox(slide, lx + 0.16, sy + 0.12, lw - 0.30, 0.24, text=t, font_size=9.2, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, lx + 0.16, sy + 0.42, lw - 0.30, 0.72, text=d, font_size=7.9, color=C_TEXT, line_spacing=1.25, margin=(0, 0, 0, 0))
        sy += 1.36

    add_rect(slide, lx, 5.32, lw, 1.06, fill=C_GREEN_BG, border=C_GREEN_TXT, border_pt=0.75)
    add_textbox(slide, lx + 0.16, 5.42, lw - 0.32, 0.22, text="为什么不另装一个外部对齐软件？",
                font_size=8.7, bold=True, color=C_GREEN_TXT, margin=(0, 0, 0, 0))
    add_textbox(slide, lx + 0.16, 5.68, lw - 0.32, 0.62,
                text="① 外部对齐软件和 CosyVoice2 “不是一家人”，容易时间对不上号；\n② 少装一个依赖包就少一分报错风险，离线部署更干净、更快。",
                font_size=7.8, color=C_TEXT, line_spacing=1.28, margin=(0, 0, 0, 0))

    rx = lx + lw + 0.24
    rw = CONTENT_W - lw - 0.24
    add_image_fit(
        slide, FIG_DIR / "fig4_case_locality.png",
        rx, 1.24, rw, 3.60,
        pad=0.06, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="论文原图大白话解读：横轴是说话时间，蓝线是两条候选文字的违和度差。一旦某条漏词或读错，曲线立刻在那半秒窜出醒目尖峰！",
        caption_h=0.30, caption_size=7.0,
    )

    add_rect(slide, rx, 4.98, rw, 1.40, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.8)
    add_textbox(slide, rx + 0.16, 5.08, rw - 0.32, 0.24, text="看图说话：真实录音 SPGISpeech 上的两处秒级抓包",
                font_size=8.9, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
    tb = add_textbox(slide, rx + 0.16, 5.38, rw - 0.32, 0.90, margin=(0, 0, 0, 0))
    for j, (tag, txt) in enumerate([
        ("抓包 1 · 开头漏词：", "候选 1 漏掉了句首的 “We're”，曲线在最左侧立刻拉出高高的尖峰，精准标出缺词位置。"),
        ("抓包 2 · 读音错词：", "候选 2 把 “leased” 错写成 “lit”，后面大半句完全一致、曲线贴着零波动，唯独 “lit” 那一小段冒出明显尖峰。"),
        ("核心启示：", "其他地方都对时信号非常安静，出错处才爆发尖峰——这为后面“只换出错的那一小段”打下了基础。"),
    ]):
        add_rich_para(tb.text_frame, [(tag, 7.8, True, C_RED_DARK if j < 2 else C_NAVY), (txt, 7.8, False, C_TEXT)],
                      first=(j == 0), line_spacing=1.24, space_after=4)


def build_slide_07_refinement(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="怎么改错：整句挑最好、争议片段择优拼接、再与投票法联合",
        tldr="大家看法一致的地方直接保留，吵架的片段按“谁更贴合原声”择优拼接，超过 98% 的合并结果都更贴合原声。",
        page_num=7,
        chapter_idx=1,
        takeaway="把 READ 当“裁判”既能帮单模型挑整句，又能帮多模型逐段取长补短，最后还能跟传统投票法强强联手。",
    )

    add_image_fit(
        slide, FIG_DIR / "fig2_segment_level.png",
        MARGIN_X, 1.24, CONTENT_W, 2.74,
        pad=0.06, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="论文原图大白话解读：三个模型各写了一句话，绿色勾的地方大家意见一样直接留着；黄感叹号的地方吵起来了，按“违和度最低”分别选出最像原声的那半句再拼在一起。",
        caption_h=0.30, caption_size=7.0,
    )

    cols = [
        ("用法一 · 整句挑最好的", "适合单个识别模型", C_NAVY, [
            "让同一个模型多吐出前 5 条备选句子；",
            "每条分别用 CosyVoice2 算一遍总违和度；",
            "谁的违和度最低（最贴合原声），就选谁当最终答案；",
            "优点：简单稳健，零风险即插即用。",
        ]),
        ("用法二 · 争议片段择优拼接", "适合多个模型合作（最抗噪）", C_RED, [
            "先标出大家看法一样的“共识区”和吵架的“争议区”；",
            "切成“一段争议 + 紧随的共识”，逐段挑违和度最小的拼起来；",
            "实测超过 98% 的合并结果，在每一段都同步更贴合原声；",
            "极吵时（如 0 分贝）明显碾压单个模型和传统投票。",
        ]),
        ("用法三 · 和传统投票法强强联合", "兼顾干净与略吵场景", C_NAVY, [
            "把“片段拼接出来的新答案”当成一位新成员，和原来各位选手一起送进传统投票法；",
            "干净场景下它能再压低一点错误率（例如 LibriSpeech-clean 降到 1.49%）；",
            "相当于既留住了多数人投票的稳定性，又注入了声学核对的把关。",
        ]),
    ]
    cw, gap = (CONTENT_W - 0.36) / 3, 0.18
    for i, (t, sub, col, pts) in enumerate(cols):
        cx = MARGIN_X + i * (cw + gap)
        add_rect(slide, cx, 4.14, cw, 1.72, fill=C_RED_PALE if col == C_RED else C_WHITE,
                 border=C_RED_MID if col == C_RED else C_BORDER, border_pt=0.8)
        add_rect(slide, cx, 4.14, cw, 0.055, fill=col, border=None)
        add_textbox(slide, cx + 0.16, 4.28, cw - 0.32, 0.24, text=t, font_size=9.5, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, cx + 0.16, 4.53, cw - 0.32, 0.20, text=sub, font_size=7.4, bold=True, color=C_MUTED, margin=(0, 0, 0, 0))
        tb = add_textbox(slide, cx + 0.16, 4.78, cw - 0.32, 0.98, margin=(0, 0, 0, 0))
        for j, pt in enumerate(pts):
            add_rich_para(tb.text_frame, [("▸ ", 7.6, True, col), (pt, 7.5, False, C_TEXT)],
                          first=(j == 0), line_spacing=1.20, space_after=3.5)

    add_rect(slide, MARGIN_X, 5.96, CONTENT_W, 0.44, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.75)
    tb = add_textbox(slide, MARGIN_X + 0.18, 5.96, CONTENT_W - 0.36, 0.44, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_rich_para(tb.text_frame, [
        ("防跑偏小技巧（0.95 主力微偏置）：", 8.4, True, C_NAVY),
        ("先挑出平时平均违和度最低的最强主力模型，给它的得分打个“九五折”微偏置——声音核对没把握时优先信任主力模型，遇到真错音时才果断切换。", 8.2, False, C_TEXT),
    ], first=True, line_spacing=1.15, space_after=0)


def build_slide_08_exp1_corr(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="实证一 · 相关性：声音违和度越高错词越多，而且越吵反而越灵",
        tldr="违和度指标和真实词错率的相关度从安静的 0.7213 一路涨到极吵 0 分贝的 0.8539，专治嘈杂难听录音。",
        page_num=8,
        chapter_idx=2,
        takeaway="当传统打分方法在噪音里纷纷失明时，READ 反而越来越靠谱，这正是它在真实世界最大的价值。",
    )

    add_image_fit(
        slide, FIG_DIR / "fig3_scatter_corr.png",
        MARGIN_X, 1.24, 7.35, 5.14,
        pad=0.06, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="论文原图大白话解读：横轴是真实词错率，纵轴是“比正确文字违和很多”的时长占比。点越往右上斜着排成一条直线，说明抓错越准！",
        caption_h=0.30, caption_size=7.0,
    )

    rx = MARGIN_X + 7.55
    rw = CONTENT_W - 7.55
    add_textbox(slide, rx, 1.24, rw, 0.24, text="四种噪声强度下的相关度变化（越接近 1 越准）",
                font_size=8.7, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))

    corrs = [
        ("安静录音", "0.7213", "起步就很强，日常够用", C_NAVY),
        ("轻噪 20 分贝", "0.7711", "提升 +0.05，开始显威力", C_NAVY),
        ("中噪 10 分贝", "0.8015", "突破 0.80，优势越拉越大", C_RED_DARK),
        ("极吵 0 分贝", "0.8539", "噪音和人声一样大时最准！", C_RED),
    ]
    cw, ch = (rw - 0.14) / 2, 0.96
    for i, (lab, val, sub, col) in enumerate(corrs):
        cx = rx + (i % 2) * (cw + 0.14)
        cy = 1.56 + (i // 2) * (ch + 0.12)
        add_rect(slide, cx, cy, cw, ch, fill=C_RED_PALE if i == 3 else C_BG_LIGHT,
                 border=C_RED_MID if i == 3 else C_BORDER, border_pt=0.8)
        add_rect(slide, cx, cy, cw, 0.05, fill=col, border=None)
        add_textbox(slide, cx + 0.10, cy + 0.12, cw - 0.20, 0.22, text=lab, font_size=8.0, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, cx + 0.10, cy + 0.35, cw - 0.20, 0.30, text=val, font_size=15.0, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, cx + 0.10, cy + 0.68, cw - 0.20, 0.20, text=sub, font_size=6.8, color=C_SUB, margin=(0, 0, 0, 0))

    add_rect(slide, rx, 3.80, rw, 2.58, fill=C_WHITE, border=C_BORDER, border_pt=0.8)
    add_rect(slide, rx, 3.80, 0.06, 2.58, fill=C_NAVY, border=None)
    add_textbox(slide, rx + 0.18, 3.92, rw - 0.34, 0.26, text="为什么背景越吵，READ 反而越灵？",
                font_size=9.5, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    tb = add_textbox(slide, rx + 0.18, 4.26, rw - 0.34, 1.98, margin=(0, 0, 0, 0))
    for j, (tag, txt) in enumerate([
        ("原因 1 · 错得更离谱：", "安静时识别模型顶多写错一两个小虚词，声音差得不多；吵闹时它经常乱编一大串不着边际的话，违和度差距瞬间拉满，一眼就能抓现行。"),
        ("原因 2 · 相关度不是 1 很正常：", "有些错误读音几乎一样（比如同音字或单复数），纯靠声音本来就难分，这时候就需要配合语言习惯来把关——也说明“声学 + 文字”联合打分才是王道。"),
    ]):
        add_rich_para(tb.text_frame, [(tag, 8.0, True, C_RED_DARK if j == 0 else C_NAVY), (txt, 7.9, False, C_TEXT)],
                      first=(j == 0), line_spacing=1.26, space_after=8)


def build_slide_09_exp2_nbest(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="实证二 · 句级重排：Whisper large-v3 前 5 候选 8 个测试集全赢",
        tldr="不改识别模型权重、不花一分训练费，只靠 CosyVoice2 重排前 5 候选，最高少错 21.46%。",
        page_num=9,
        chapter_idx=2,
        takeaway="越是真实嘈杂、口语随意的长对话或演讲，前 5 候选里藏着的好答案越多，READ 提分就越猛。",
    )

    add_image_fit(
        slide, FIG_DIR / "chart_nbest_rescoring.png",
        MARGIN_X, 1.24, 7.35, 5.14,
        pad=0.05, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="图：Whisper large-v3 默认选第一条，vs READ 重排选最优条，vs 理论最好上限。下面红柱代表真实对话和演讲场景直降约两成错误！",
        caption_h=0.30, caption_size=7.0,
    )

    rx = MARGIN_X + 7.55
    rw = CONTENT_W - 7.55
    add_textbox(slide, rx, 1.24, rw, 0.24, text="8 个测试集重排成绩明细（%，* 为中英混语）",
                font_size=8.6, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))

    headers = ["测试集", "默认第一", "READ 重排", "相对变化", "理论上限"]
    rows = [
        ["LibriSpeech-clean", "2.06", "1.91", "−7.28%", "1.15"],
        ["LibriSpeech-other", "3.66", "3.48", "−4.92%", "2.15"],
        ["VCTK-noisy", "7.41", "7.19", "−2.97%", "6.14"],
        ["ASRU*", "9.96", "9.67", "−2.91%", "6.20"],
        ["TEDLIUM3", "4.22", "3.40", "−19.43%", "2.71"],
        ["SPGISpeech", "4.24", "3.33", "−21.46%", "2.15"],
        ["SWBD 对话", "15.02", "11.93", "−20.57%", "10.51"],
        ["TALCS* 混语", "18.94", "14.98", "−20.91%", "13.07"],
    ]
    tbl_sh = slide.shapes.add_table(len(rows) + 1, 5, Inches(rx), Inches(1.52), Inches(rw), Inches(2.94))
    tbl = tbl_sh.table
    for ci, w in enumerate([1.48, 0.80, 0.84, 0.88, 0.823]):
        tbl.columns[ci].width = Inches(w)
    tbl.rows[0].height = Inches(0.32)
    for ci, h in enumerate(headers):
        style_table_cell(tbl.cell(0, ci), h, size=7.1, bold=True, color=C_WHITE, bg=C_NAVY,
                         align=PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER, border_hex="1F3A5F", pad_lr=0.03)
    for ri, rdata in enumerate(rows):
        tbl.rows[ri + 1].height = Inches(0.327)
        hi = ri >= 4
        for ci, val in enumerate(rdata):
            style_table_cell(
                tbl.cell(ri + 1, ci), val, size=7.2,
                bold=(hi and ci in (2, 3)) or ci == 0,
                color=C_RED_DARK if (hi and ci in (2, 3)) else C_TEXT,
                bg=C_RED_PALE if hi else (C_BG_LIGHT if ri % 2 == 1 else C_WHITE),
                align=PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER,
                border_hex="F6C8CA" if hi else "D9D9D9", pad_lr=0.03
            )

    add_rect(slide, rx, 4.62, rw, 1.76, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.8)
    add_textbox(slide, rx + 0.16, 4.74, rw - 0.32, 0.24, text="为什么这 4 个真实测试集暴降约 20%？",
                font_size=8.9, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    add_textbox(slide, rx + 0.16, 5.04, rw - 0.32, 1.24,
                text="• 在自然对话（SWBD）、中英混语（TALCS）、公开演讲（TEDLIUM3）和财经录音（SPGISpeech）里，Whisper 自己的第 1 名经常输给第 2～5 名；\n• READ 靠真实声音一一把关，把藏在后面的正确句子稳稳捞回第 1 名——TALCS 甚至把“默认与理想上限”之间近 7 成差距直接填平！",
                font_size=7.7, color=C_TEXT, line_spacing=1.28, margin=(0, 0, 0, 0))


def build_slide_10_exp3_comb(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="实证三 · 多模型合作：干净场景刷新低，0 分贝极吵全线逆转崩盘",
        tldr="四个不同架构模型合作时，传统投票法一遇中英混语或极吵就崩，READ 片段拼接却在 0 分贝 8 集全赢。",
        page_num=10,
        chapter_idx=2,
        takeaway="干净场景联合投票、吵闹和混语交给 READ 片段拼接，能把多模型合作的优势榨到极致。",
    )

    hw = (CONTENT_W - 0.24) / 2
    add_image_fit(
        slide, FIG_DIR / "chart_syscomb_clean.png",
        MARGIN_X, 1.24, hw, 3.84,
        pad=0.05, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="左图：干净录音合作（Whisper large-v3 / medium + NVIDIA NeMo + Qwen2.5-Omni）。中英混语 TALCS 上传统投票崩到 20.84%，READ 压到 8.22%。",
        caption_h=0.34, caption_size=6.9,
    )
    add_image_fit(
        slide, FIG_DIR / "chart_noisy_robustness.png",
        MARGIN_X + hw + 0.24, 1.24, hw, 3.84,
        pad=0.05, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="右图：0 分贝极吵（人声和噪声一样响）时，READ 片段拼接 8 个测试集全部反超最强单模型和传统投票法，而且越吵领先越多。",
        caption_h=0.34, caption_size=6.9,
    )

    cards = [
        ("干净英语：联合投票创新低", C_NAVY,
         "“传统投票 + READ 联合”在英文库刷新最佳：\nLibriSpeech-clean 1.49% · other 2.97% · VCTK-noisy 1.52%。"),
        ("中英混语：碾压传统投票崩盘", C_RED,
         "干净 TALCS 混语：传统投票 20.84% vs READ 片段拼接 8.22%；\n0 分贝极吵 TALCS：传统投票 46.31% vs READ 30.03%（少错 35.2%）。"),
        ("0 分贝极吵：8 集全线逆转", C_RED,
         "LibriSpeech-clean 从单模型 6.81% / 投票 11.53% 压到 4.87%（比投票少错 57.8%）；8 个库全部排第一，真正越吵越稳。"),
    ]
    cw = (CONTENT_W - 0.36) / 3
    for i, (t, col, d) in enumerate(cards):
        cx = MARGIN_X + i * (cw + 0.18)
        add_rect(slide, cx, 5.26, cw, 1.14, fill=C_RED_PALE if col == C_RED else C_BG_LIGHT,
                 border=C_RED_MID if col == C_RED else C_BORDER, border_pt=0.8)
        add_rect(slide, cx, 5.26, cw, 0.05, fill=col, border=None)
        add_textbox(slide, cx + 0.14, 5.40, cw - 0.28, 0.24, text=t, font_size=9.2, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, cx + 0.14, 5.68, cw - 0.28, 0.62, text=d, font_size=7.6, color=C_TEXT, line_spacing=1.24, margin=(0, 0, 0, 0))


def build_slide_11_industrial(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="工业落地：从论文到思必驰全球开源第一的“双引擎”进化",
        tldr="思必驰把 READ 一鱼两吃：轻量版练进模型肚子实现零耗时，旗舰版升级成正反双向联合打分拿下双料第一。",
        page_num=11,
        chapter_idx=2,
        takeaway="论文里一个聪明的离线校验指标，经过工程化演化就能变成登顶全球榜单的杀手锏。",
    )

    # Evolution diagram: paper -> two industrial tracks
    px, pw = MARGIN_X, 3.65
    add_rect(slide, px, 1.24, pw, 3.66, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.85)
    add_rect(slide, px, 1.24, pw, 0.36, fill=C_NAVY, border=None)
    add_textbox(slide, px + 0.16, 1.24, pw - 0.32, 0.36, text="论文原型 · READ（2026 年中）",
                font_size=9.2, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_textbox(slide, px + 0.20, 1.78, pw - 0.40, 2.90,
                text="• 裁判模型：冻结 CosyVoice2\n\n• 核心动作：照着候选字逐帧计算原声违和度\n\n• 主要用法：单模型前 5 候选重排、多模型争议片段择优拼接\n\n• 已验证亮点：免训练最高少错 21.46%，0 分贝极吵稳赢传统投票法",
                font_size=8.3, color=C_TEXT, line_spacing=1.32, margin=(0, 0, 0, 0))

    add_arrow_right(slide, px + pw + 0.16, 2.24, 0.32, 0.20, C_NAVY)
    add_arrow_right(slide, px + pw + 0.16, 3.84, 0.32, 0.20, C_RED)

    rx = px + pw + 0.64
    rw = CONTENT_W - pw - 0.64

    add_rect(slide, rx, 1.24, rw, 1.72, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.85)
    add_rect(slide, rx, 1.24, 0.07, 1.72, fill=C_NAVY, border=None)
    add_pill(slide, rx + 0.20, 1.40, 1.98, 0.24, "训练端 · 零额外推理耗时", fg=C_WHITE, bg=C_NAVY, border=C_NAVY, font_size=7.0)
    add_textbox(slide, rx + 2.30, 1.38, rw - 2.48, 0.28, text="aispeech-ASR-1206（基于 Qwen3-ASR，20.4 亿）",
                font_size=9.5, bold=True, color=C_NAVY, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_textbox(slide, rx + 0.20, 1.78, rw - 0.38, 1.04,
                text="• 在强化学习阶段，把“词错率高低”和“READ 反向听音校验分”绑成双奖励老师，直接练进主力模型权重里；\n• 上线干活时完全不用再跑语音合成模型——既享受到听音校验的好处，又能以 1 秒处理 290 秒音频的超高速度独立部署（Apache-2.0 可商用）。",
                font_size=8.1, color=C_TEXT, line_spacing=1.28, margin=(0, 0, 0, 0))

    add_rect(slide, rx, 3.16, rw, 1.74, fill=C_RED_PALE, border=C_RED_MID, border_pt=0.85)
    add_rect(slide, rx, 3.16, 0.07, 1.74, fill=C_RED, border=None)
    add_pill(slide, rx + 0.20, 3.32, 1.98, 0.24, "推理端 · 正反双向会诊", fg=C_WHITE, bg=C_RED, border=C_RED, font_size=7.0)
    add_textbox(slide, rx + 2.30, 3.30, rw - 2.48, 0.28, text="aispeech-ASR-pro-1212（旗舰集成版，203.9 亿）",
                font_size=9.5, bold=True, color=C_RED_DARK, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_textbox(slide, rx + 0.20, 3.70, rw - 0.38, 1.06,
                text="• 升级成更轻快的 Fun-CosyVoice3（0.5B）做反向听音校验，并与三家不同架构识别模型正向打分联合汇总；\n• 遇到极吵（信噪比低于 5 分贝）再引入三路音频同时验音：0.35×原录音 + 0.40×RE-USE 降噪 + 0.25×Dream-GSR 修复，彻底杜绝生成修复乱编字，干净录音零额外开销。",
                font_size=8.1, color=C_TEXT, line_spacing=1.28, margin=(0, 0, 0, 0))

    kpis = [
        ("4.70%", "开源榜总第 1 名", "aispeech-ASR-pro-1212 九集平均", C_RED),
        ("6.89%", "盲测总榜第 1 名", "击败含闭源接口在内的全部 89 家", C_NAVY),
        ("290 倍速度", "轻量版独立可商用", "把 READ 练进模型 · 零额外耗时", C_RED),
        ("0.00 秒", "干净语音额外等待", "极吵才开三路验音，兼顾快和准", C_NAVY),
    ]
    kw = (CONTENT_W - 0.45) / 4
    for i, (val, lab, sub, col) in enumerate(kpis):
        kx = MARGIN_X + i * (kw + 0.15)
        add_rect(slide, kx, 5.18, kw, 1.20, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.75)
        add_rect(slide, kx, 5.18, kw, 0.05, fill=col, border=None)
        add_textbox(slide, kx + 0.14, 5.34, kw - 0.28, 0.34, text=val, font_size=15.0, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, kx + 0.14, 5.74, kw - 0.28, 0.24, text=lab, font_size=8.5, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, kx + 0.14, 6.02, kw - 0.28, 0.24, text=sub, font_size=7.3, color=C_SUB, margin=(0, 0, 0, 0))


def build_slide_12_roadmap(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="局限与落地路线：坦诚看四个边界，分三阶段把红利拿到手",
        tldr="READ 不是万能药——线上全量硬跑会变慢，最划算的起步是先离线洗脏标注，再按难度触发和练进模型。",
        page_num=12,
        chapter_idx=2,
        takeaway="先用离线低成本把脏数据洗干净、再把听音标准练进主力模型，是性价比最高的自研落地路径。",
    )

    lx, lw = MARGIN_X, 5.55
    add_rect(slide, lx, 1.24, lw, 5.14, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.8)
    add_rect(slide, lx, 1.24, lw, 0.36, fill=C_RED, border=None)
    add_textbox(slide, lx + 0.16, 1.24, lw - 0.32, 0.36, text="工程使用前必须知道的 4 个客观边界",
                font_size=9.2, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    limits = [
        ("1", "分不清“写错 / 漏字 / 多字”", "违和度尖峰能告诉你“这里不对劲”，但光看尖峰高低还不能自动判别究竟是听错了、漏了还是多出了一个字。"),
        ("2", "吵架片段太长时会退回整句挑", "如果几个模型几乎整句话都写得不一样，切片拼接就失去了局部精细优势，自动退回整句择优。"),
        ("3", "只管声音像不像，还得防同音字", "READ 专管声音核对，碰到读音几乎一样的词，仍需搭配 0.95 主力微偏置或语言模型一起把关。"),
        ("4", "线上全量硬跑会有额外等待", "毕竟要额外跑一遍语音合成模型，不适合高并发所有请求无差别全开，更适合离线或难句按需触发。"),
    ]
    for i, (num, t, d) in enumerate(limits):
        ly = 1.74 + i * 1.13
        add_rect(slide, lx + 0.16, ly, lw - 0.32, 1.00, fill=C_WHITE, border=C_RED_MID, border_pt=0.75)
        add_rect(slide, lx + 0.16, ly, 0.055, 1.00, fill=C_RED, border=None)
        add_badge(slide, lx + 0.30, ly + 0.18, num, size=0.25, bg=C_RED, font_size=8.6)
        add_textbox(slide, lx + 0.64, ly + 0.15, lw - 0.92, 0.24, text=t, font_size=8.8, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, lx + 0.64, ly + 0.44, lw - 0.92, 0.48, text=d, font_size=7.6, color=C_TEXT, line_spacing=1.22, margin=(0, 0, 0, 0))

    rx = lx + lw + 0.24
    rw = CONTENT_W - lw - 0.24
    add_rect(slide, rx, 1.24, rw, 5.14, fill=C_WHITE, border=C_BORDER, border_pt=0.8)
    add_rect(slide, rx, 1.24, rw, 0.36, fill=C_NAVY, border=None)
    add_textbox(slide, rx + 0.16, 1.24, rw - 0.32, 0.36, text="我们自研语音识别的三阶段落地清单",
                font_size=9.2, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    phases = [
        ("第一阶段 · 0 到 1 个月", "离线洗脏标注 + 精选好数据", C_RED, [
            "怎么做：直接用支持中文的 CosyVoice 系列模型给海量伪标注录音算违和度，踢掉明显听错的脏数据。",
            "花销与收益：几乎零研发成本、不改线上服务，立刻提升训练语料纯净度。",
        ]),
        ("第二阶段 · 1 到 3 个月", "只对“吵闹和有争议”难句开启", C_NAVY, [
            "怎么做：线上先让轻模型快跑；只有信噪比低或前后拿不准的难句，才触发 READ 片段拼接复核。",
            "花销与收益：八成清晰句子零额外等待，车载、会议和外呼等嘈杂场景大幅降错。",
        ]),
        ("第三阶段 · 3 到 6 个月", "把听音标准直接练进主力模型", C_NAVY, [
            "怎么做：借鉴 aispeech-ASR-1206，把 READ 分数当强化学习奖励直接微调自家 20 亿级主力模型。",
            "花销与收益：彻底甩掉上线时跑合成模型的负担，做到又快、又准、零额外耗时。",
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
        build_slide_04_taxonomy,
        build_slide_05_principle,
        build_slide_06_localization,
        build_slide_07_refinement,
        build_slide_08_exp1_corr,
        build_slide_09_exp2_nbest,
        build_slide_10_exp3_comb,
        build_slide_11_industrial,
        build_slide_12_roadmap,
    ]
    for fn in builders:
        fn(prs)
    prs.save(str(OUT_PPTX))
    print(f"[OK] Built {OUT_PPTX} ({len(prs.slides)} slides, {OUT_PPTX.stat().st_size // 1024} KB)")


if __name__ == "__main__":
    main()
