#!/usr/bin/env python3
"""Build a 12-slide native editable Huawei-style PPTX for TIMUSE (arXiv:2610.34814v1, NO speaker notes)."""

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
OUT_PPTX = BASE_DIR / "TIMUSE_论文深度洞察.pptx"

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
FONT_MONO = "DejaVu Sans Mono"

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)
MARGIN_X = 0.48
CONTENT_W = 13.333 - 2 * MARGIN_X  # 12.373 in
TOTAL_SLIDES = 12

FOOTER_DEFAULT = "来源：Guo et al., TIMUSE, arXiv:2610.34814v1 (2026-10) · 上海交通大学 X-LANCE Lab × 清华大学"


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


def set_cell_border(cell, color_hex: str = "D9D9D9", width_pt: float = 0.6,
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


def set_cell_margins(cell, l: float = 0.05, r: float = 0.05, t: float = 0.028, b: float = 0.028) -> None:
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
                line_spacing: float = 1.18,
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
                  line_spacing: float = 1.2,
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
                  caption_h: float = 0.22,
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
            align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP, line_spacing=1.06,
            margin=(0.01, 0.01, 0.0, 0.0)
        )
    return pic


def add_chapter_nav(slide, active_idx: int) -> None:
    labels = ["洞察分析", "技术解构", "实证与落地"]
    seg_w, seg_h = 0.96, 0.30
    start_x = 13.333 - MARGIN_X - seg_w * 3
    y = 0.24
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


def add_slide_chrome(slide, title: str, subtitle: str, page_num: int,
                     chapter_idx: Optional[int] = None,
                     viewpoint_label: Optional[str] = None,
                     viewpoint_text: Optional[str] = None,
                     footer_source: str = FOOTER_DEFAULT) -> None:
    bg = slide.background
    bg.fill.solid()
    bg.fill.fore_color.rgb = C_WHITE

    add_rect(slide, 0, 0, 13.333, 0.045, fill=C_RED, border=None)

    title_w = CONTENT_W - (2.98 if chapter_idx is not None else 0.0)
    add_textbox(
        slide, MARGIN_X, 0.20, title_w, 0.42,
        text=title, font_size=14.5, bold=True, color=C_BLACK,
        align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.05,
        margin=(0.0, 0.02, 0.0, 0.0)
    )
    if chapter_idx is not None:
        add_chapter_nav(slide, chapter_idx)

    add_textbox(
        slide, MARGIN_X, 0.65, CONTENT_W, 0.27,
        text=subtitle, font_size=9.1, color=C_SUB,
        align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0)
    )
    add_rect(slide, MARGIN_X, 0.96, CONTENT_W, 0.014, fill=C_BORDER, border=None)

    if viewpoint_label and viewpoint_text:
        vy, vh = 6.60, 0.48
        add_rect(slide, MARGIN_X, vy, CONTENT_W, vh, fill=C_RED_PALE, border=C_RED_MID, border_pt=0.75)
        add_rect(slide, MARGIN_X, vy, 0.065, vh, fill=C_RED, border=None)
        tb = add_textbox(slide, MARGIN_X + 0.17, vy, CONTENT_W - 0.26, vh,
                         valign=MSO_ANCHOR.MIDDLE, margin=(0, 0.02, 0, 0))
        add_rich_para(
            tb.text_frame,
            [(viewpoint_label, 9.5, True, C_RED), (viewpoint_text, 9.1, False, C_BLACK)],
            first=True, line_spacing=1.12, space_after=0
        )

    add_textbox(slide, MARGIN_X, 7.15, CONTENT_W - 1.0, 0.24,
                text=footer_source, font_size=7.2, color=C_MUTED,
                valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_textbox(slide, 13.333 - MARGIN_X - 0.9, 7.15, 0.9, 0.24,
                text=f"{page_num} / {TOTAL_SLIDES}", font_size=7.8, color=C_MUTED,
                align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))


def add_badge(slide, x: float, y: float, text: str, size: float = 0.24,
              bg: RGBColor = C_RED, font_size: float = 8.4):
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
                     border_hex: str = "D9D9D9", pad_lr: float = 0.035, pad_tb: float = 0.022) -> None:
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
    p.line_spacing = 1.07
    r = p.add_run()
    r.text = text
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.color.rgb = color
    set_east_asian_font(r, font_name)


# ---------------------------------------------------------------------------
# Slide Builders (1–12, STRICTLY NO Speaker Notes)
# ---------------------------------------------------------------------------
def build_slide_01_cover(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = C_WHITE

    add_rect(slide, 0, 0, 13.333, 0.08, fill=C_RED, border=None)

    add_textbox(slide, 0.72, 1.05, 6.4, 0.30,
                text="前沿语音生成论文深度洞察 · 2026 年 10 月",
                font_size=10.6, bold=True, color=C_RED, margin=(0, 0, 0, 0))

    tb = add_textbox(slide, 0.72, 1.48, 6.45, 2.05, margin=(0, 0, 0, 0))
    add_rich_para(tb.text_frame, [("TIMUSE 论文深度洞察", 32.0, True, C_BLACK)],
                  first=True, line_spacing=1.12, space_after=8)
    add_rich_para(tb.text_frame, [("文本扩散语言模型驱动的\n通用语音增强新范式", 22.0, True, C_BLACK)],
                  line_spacing=1.28, space_after=0)

    add_rect(slide, 0.72, 3.68, 1.70, 0.055, fill=C_RED, border=None)

    add_textbox(slide, 0.72, 3.92, 6.35, 0.74,
                text="TIMUSE: Text-Initialized Masked Semantic Token Modeling for Universal Speech Enhancement\nYiwei Guo, Hao Qiu, Mohan Ye, Zhijie Deng*, Zehua Chen, Kai Yu* · arXiv:2610.34814v1\n上海交通大学 X-LANCE Lab × 清华大学计算机科学与技术系",
                font_size=9.3, color=C_SUB, line_spacing=1.40, margin=(0, 0, 0, 0))

    cards = [
        ("12 / 12 全胜", "控变量双基准全部第一"),
        ("OVRL 3.225", "NISQA 4.042 全场最高"),
        ("RTF = 0.104", "RTX 5090 (2步+8步推理)"),
    ]
    cw, gap = 2.00, 0.16
    for i, (k, v) in enumerate(cards):
        cx = 0.72 + i * (cw + gap)
        add_rect(slide, cx, 5.05, cw, 0.84, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.75)
        add_rect(slide, cx, 5.05, cw, 0.05, fill=C_RED if i == 0 else C_NAVY, border=None)
        add_textbox(slide, cx + 0.12, 5.19, cw - 0.24, 0.32, text=k, font_size=13.0, bold=True,
                    color=C_RED_DARK if i == 0 else C_NAVY, margin=(0, 0, 0, 0))
        add_textbox(slide, cx + 0.12, 5.53, cw - 0.24, 0.26, text=v, font_size=7.9, color=C_SUB, margin=(0, 0, 0, 0))

    add_image_fit(slide, FIG_DIR / "cover_timuse_visual.png", 7.35, 1.15, 5.45, 4.75,
                  pad=0.06, frame_border=C_BORDER, frame_fill=C_WHITE)

    add_rect(slide, 0.72, 6.72, 11.89, 0.015, fill=C_BORDER, border=None)
    add_textbox(slide, 0.72, 6.84, 9.5, 0.28,
                text="汇报版 · 原生可编辑 PowerPoint · 12 页 · 无演讲稿（含原始论文图与 300 DPI 自绘数据图）",
                font_size=8.0, color=C_MUTED, margin=(0, 0, 0, 0))
    add_textbox(slide, 11.0, 6.84, 1.61, 0.28, text="2026 年 12 月",
                font_size=8.0, color=C_MUTED, align=PP_ALIGN.RIGHT, margin=(0, 0, 0, 0))


def build_slide_02_agenda(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="核心结论与报告脉络：语义扩散破局质量与保真跷跷板",
        subtitle="首次证实将预训练文本扩散语言模型（Dream-7B）迁移至通用语音增强，在极端退化下释放显著语言先验红利",
        page_num=2,
        viewpoint_label="核心判断｜",
        viewpoint_text="TIMUSE 的成功源于清晰的贡献层级：语义 Token 奠定保真底座，掩码生成建模（MGM）释放双向上下文，文本 DLM 初始化攻克极端失真。",
    )

    add_rect(slide, MARGIN_X, 1.18, CONTENT_W, 1.18, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.85)
    add_rect(slide, MARGIN_X, 1.18, 0.075, 1.18, fill=C_NAVY, border=None)
    add_textbox(slide, MARGIN_X + 0.24, 1.29, 2.2, 0.26, text="一句话核心洞见",
                font_size=9.5, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    tb = add_textbox(slide, MARGIN_X + 0.24, 1.56, CONTENT_W - 0.50, 0.72, margin=(0, 0, 0, 0))
    add_rich_para(tb.text_frame, [
        ("传统离散通用语音增强常陷于“听感好但改词/变声”的 ", 11.1, False, C_TEXT),
        ("质量–保真跷跷板", 11.1, True, C_RED),
        ("。TIMUSE 将任务解耦为两阶段：先用 ", 11.1, False, C_TEXT),
        ("LoRA 微调 Dream-7B 文本 DLM", 10.9, True, C_NAVY),
        ("（162M 参数）结合多层加权 Whisper 特征修复 ", 11.1, False, C_TEXT),
        ("S³ 语义 Token", 10.9, True, C_RED),
        ("，再由带 ", 11.1, False, C_TEXT),
        ("Token-Only CFG", 10.9, True, C_NAVY),
        (" 的流匹配（CFM）锁住原说话人音色并重建 24 kHz 波形。", 11.1, False, C_TEXT),
    ], first=True, line_spacing=1.32, space_after=0)

    chapters = [
        ("01", "洞察分析", "第 3–4 页", C_NAVY, [
            "剖析离散 USE 质量–保真失衡与四大核心痛点",
            "系统对比连续回归、离散声学、离散 AR 与 TIMUSE",
            "阐明文本 DLM 双向掩码建模与任务天然契合性",
        ]),
        ("02", "技术解构", "第 5–7 页", C_RED, [
            "嵌入 Fig.1 原图拆解 16 kHz 语义 + 24 kHz 声学解耦",
            "详解多层 Whisper 加权、LoRA r=64 与有界余弦掩码",
            "解构 Token-Only CFG (γ=0.5) 与两阶段在线退化课程",
        ]),
        ("03", "实证与落地", "第 8–12 页", C_NAVY, [
            "解读 URGENT 2026 系统级对比与 AATC 12/12 全胜",
            "剖析 162M 同预算消融层级及 Fig.2 极端退化 95%CI 增益",
            "复盘思必驰 Dream-GSR native162m 解耦防幻觉落地",
        ]),
    ]
    cw, gap = (CONTENT_W - 0.36) / 3, 0.18
    for i, (num, cname, pages, acc, items) in enumerate(chapters):
        cx = MARGIN_X + i * (cw + gap)
        add_rect(slide, cx, 2.66, cw, 2.28, fill=C_WHITE, border=C_BORDER, border_pt=0.8)
        add_rect(slide, cx, 2.66, cw, 0.06, fill=acc, border=None)
        add_textbox(slide, cx + 0.18, 2.86, 0.56, 0.38, text=num, font_size=20.0, bold=True, color=acc, margin=(0, 0, 0, 0))
        add_textbox(slide, cx + 0.72, 2.90, 2.1, 0.32, text=cname, font_size=13.5, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_pill(slide, cx + cw - 0.98, 2.92, 0.82, 0.26, pages, fg=acc,
                 bg=C_RED_PALE if acc == C_RED else C_NAVY_PALE,
                 border=C_RED_MID if acc == C_RED else C_NAVY_BORDER, font_size=7.4)
        add_rect(slide, cx + 0.18, 3.36, cw - 0.36, 0.012, fill=C_BORDER, border=None)
        tb = add_textbox(slide, cx + 0.18, 3.50, cw - 0.36, 1.32, margin=(0, 0, 0, 0))
        for j, it in enumerate(items):
            add_rich_para(tb.text_frame, [("▪  ", 9.0, True, acc), (it, 9.0, False, C_TEXT)],
                          first=(j == 0), line_spacing=1.28, space_after=6)

    kpis = [
        ("162M", "LoRA 可训练参数", "冻结 Dream-7B，高效迁移先验", C_NAVY),
        ("+5.80 pp", "URGENT 控变量 CAcc", "较同配方最强 SenSE 显著跃升", C_RED),
        ("0.640", "URGENT SpkSim 保真", "离散组第一（较 SenSE +0.048）", C_NAVY),
        ("2 + 8 步", "极简迭代推理步数", "2步掩码 + 8步CFM · RTF 0.104", C_RED),
    ]
    kw = (CONTENT_W - 0.45) / 4
    for i, (val, lab, sub, col) in enumerate(kpis):
        kx = MARGIN_X + i * (kw + 0.15)
        add_rect(slide, kx, 5.24, kw, 1.08, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.75)
        add_textbox(slide, kx + 0.14, 5.36, kw - 0.28, 0.36, text=val, font_size=16.5, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, kx + 0.14, 5.75, kw - 0.28, 0.24, text=lab, font_size=8.6, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, kx + 0.14, 5.99, kw - 0.28, 0.24, text=sub, font_size=7.6, color=C_SUB, margin=(0, 0, 0, 0))


def build_slide_03_challenge(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="离散语音增强深陷质量—保真跷跷板，极端退化急需语言先验",
        subtitle="通用语音增强（USE）同时面对噪声、混响、限带、削波与丢包复合畸变，现有离散生成方案常顾此失彼",
        page_num=3,
        chapter_idx=0,
        viewpoint_label="核心矛盾｜",
        viewpoint_text="“听起来很干净”不等于“说对了话、像同一个人”——如何在保持高感知质量的同时锁住内容准确率与音色相似度，是 USE 的真正难题。",
    )

    lx, lw = MARGIN_X, 5.35
    add_rect(slide, lx, 1.18, lw, 5.18, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.8)
    add_rect(slide, lx, 1.18, lw, 0.38, fill=C_NAVY, border=None)
    add_textbox(slide, lx + 0.16, 1.18, lw - 0.32, 0.38, text="实证证据：URGENT 2026 离散基线的严重保真塌缩",
                font_size=9.4, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    # Horizontal comparison bars: CAcc & SpkSim collapse
    add_rect(slide, lx + 0.18, 1.72, lw - 0.36, 2.52, fill=C_WHITE, border=C_BORDER, border_pt=0.75)
    add_textbox(slide, lx + 0.30, 1.82, lw - 0.60, 0.24, text="离散声学 Token 模型：感知尚可但内容/音色严重漂移",
                font_size=8.6, bold=True, color=C_RED_DARK, margin=(0, 0, 0, 0))
    rows_e = [
        ("AnyEnhance", 53.51, 0.451, C_MUTED),
        ("UniSE", 59.22, 0.508, C_MUTED),
        ("LLaSE-G1", 61.23, 0.460, C_MUTED),
        ("Metis-SE (语义)", 74.80, 0.511, C_NAVY),
        ("TIMUSE (本文)", 80.61, 0.640, C_RED),
    ]
    for i, (m, cacc, spk, col) in enumerate(rows_e):
        ry = 2.18 + i * 0.39
        add_textbox(slide, lx + 0.30, ry, 1.25, 0.28, text=m, font_size=7.6, bold=(i == 4),
                    color=C_RED_DARK if i == 4 else C_TEXT, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        bw_c = (cacc / 100.0) * 2.15
        add_rect(slide, lx + 1.58, ry + 0.04, bw_c, 0.19, fill=col, border=None)
        add_textbox(slide, lx + 1.62 + bw_c, ry, 0.62, 0.28, text=f"{cacc:.1f}%",
                    font_size=7.1, bold=(i == 4), color=col, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_pill(slide, lx + 4.18, ry + 0.03, 0.78, 0.21, f"Spk {spk:.2f}",
                 fg=C_RED_DARK if i == 4 else C_NAVY,
                 bg=C_RED_PALE if i == 4 else C_NAVY_PALE,
                 border=C_RED_MID if i == 4 else C_NAVY_BORDER, font_size=6.5)

    # Bottom left explanation card: 6 real-world compound degradations
    add_rect(slide, lx + 0.18, 4.42, lw - 0.36, 1.76, fill=C_WHITE, border=C_NAVY_BORDER, border_pt=0.75)
    add_textbox(slide, lx + 0.30, 4.52, lw - 0.60, 0.24, text="真实世界 USE 面临的多重复合退化（直接抹除音素证据）",
                font_size=8.6, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    degs = ["加性噪声", "房间混响", "带宽限制 / 降采样", "硬削波失真", "μ-law 低比特量化", "丢包 / 编解码损伤"]
    for i, dg in enumerate(degs):
        dx = lx + 0.30 + (i % 2) * 2.38
        dy = 4.86 + (i // 2) * 0.40
        add_rect(slide, dx, dy, 2.24, 0.31, fill=C_BG_GRAY, border=C_BORDER, border_pt=0.55)
        add_textbox(slide, dx + 0.10, dy, 2.04, 0.31, text=f"▪  {dg}", font_size=7.9, color=C_TEXT,
                    valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    # Right panel: 4 challenge cards
    rx = lx + lw + 0.24
    rw = CONTENT_W - lw - 0.24
    challenges = [
        ("1", "质量与保真的结构性跷跷板（Quality–Fidelity Trade-off）",
         "离散序列生成擅长合成悦耳干净的语音波形，但生成自由度过高时常“脑补”出错词或篡改原说话人音色，反而伤害下游 ASR 与声纹识别。",
         "痛点：主观听感高 ≠ 内容/身份忠实", C_RED),
        ("2", "声学 Token 联合建模负担过重",
         "AnyEnhance、UDSE、UniSE 等直接预测 codec 声学 token，把语言内容与音色/声学细节混在同一码本中，导致语义恢复难度成倍上升。",
         "痛点：应先恢复紧凑语义，再重建声学", C_NAVY),
        ("3", "自回归（AR）单向解码浪费完整语音语境",
         "SenSE 等采用从左到右的 AR 语义预测，然而在非流式 USE 中整句退化语音已完全可见，局部缺失音素需要前后双向上下文共同推断。",
         "痛点：单向视野限制上下文补全能力", C_RED),
        ("4", "极端声学毁损时缺少强语言先验兜底",
         "当强噪、严重限带、4 级量化或 40% 丢包彻底摧毁某段音频的声学证据时，从零训练的小型声学模型难以准确猜出被掩蔽的词句。",
         "痛点：亟需引入预训练文本语言先验", C_NAVY),
    ]
    ch_h, ch_gap = 1.18, 0.15
    for i, (num, title_c, desc, tag, acc) in enumerate(challenges):
        cy = 1.18 + i * (ch_h + ch_gap)
        add_rect(slide, rx, cy, rw, ch_h, fill=C_WHITE, border=C_BORDER, border_pt=0.8)
        add_rect(slide, rx, cy, 0.06, ch_h, fill=acc, border=None)
        add_badge(slide, rx + 0.18, cy + 0.18, num, size=0.28, bg=acc, font_size=9.5)
        add_textbox(slide, rx + 0.56, cy + 0.15, rw - 0.72, 0.28, text=title_c,
                    font_size=10.0, bold=True, color=C_BLACK, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_textbox(slide, rx + 0.56, cy + 0.45, rw - 0.72, 0.46, text=desc,
                    font_size=8.2, color=C_TEXT, line_spacing=1.22, margin=(0, 0, 0, 0))
        add_pill(slide, rx + 0.56, cy + 0.90, 2.55, 0.21, tag, fg=acc,
                 bg=C_RED_PALE if acc == C_RED else C_NAVY_PALE,
                 border=C_RED_MID if acc == C_RED else C_NAVY_BORDER, font_size=6.8)


def build_slide_04_paradigms(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="从连续回归到文本初始化掩码扩散，四代 USE 范式全面对比",
        subtitle="理清连续域增强、离散声学生成、离散 AR 语义生成与 TIMUSE 掩码语义扩散的本质演进脉络",
        page_num=4,
        chapter_idx=0,
        viewpoint_label="范式定位｜",
        viewpoint_text="TIMUSE 首次把文本扩散语言模型（DLM）确立为语义修复底座，不仅补齐双向语言先验，更预留自然语言指令控制接口。",
    )

    # Top native matrix table
    headers = ["技术范式", "代表系统", "目标空间", "建模与解码方式", "上下文视野", "语言先验", "优势与核心瓶颈"]
    rows = [
        ["连续域判别 / 流模型", "BSRNN-Flow\nUniPASE, Sidon", "波形 / 频谱\n连续特征", "回归 / 连续流匹配", "双向 / 时频", "弱（偏声学）", "保真上限极高，但缺乏统一语言接口与强语义补全"],
        ["离散声学 Token", "AnyEnhance\nUDSE, UniSE", "Codec 声学\nToken", "掩码 / AR 生成", "视架构而定", "无 / 弱", "感知好但语言与音色耦合，CAcc 易跌至 53–61%"],
        ["离散 AR 语义 Token", "Metis-SE\nSenSE", "语义 Token\n+ CFM/声码器", "单向自回归（AR）\n逐 token 生成", "单向因果", "无（随机起训）", "语义解耦大幅提保真，但无法双向上下文补全"],
        ["文本初始化掩码语义扩散", "TIMUSE\n（本文）", "S³ 单码本语义\n+ 连续 Mel CFM", "Dream-7B LoRA\n2步 MGM + 8步 CFM", "全句双向", "强（文本 DLM\n预训练先验）", "质量—保真兼得，极端退化显著胜出；7B底座显存较高"],
    ]
    tbl_sh = slide.shapes.add_table(5, 7, Inches(MARGIN_X), Inches(1.22), Inches(CONTENT_W), Inches(3.05))
    tbl = tbl_sh.table
    col_w = [1.85, 1.48, 1.42, 1.72, 1.08, 1.25, 3.573]
    for ci, cw in enumerate(col_w):
        tbl.columns[ci].width = Inches(cw)

    tbl.rows[0].height = Inches(0.40)
    for ci, h in enumerate(headers):
        style_table_cell(tbl.cell(0, ci), h, size=8.4, bold=True, color=C_WHITE, bg=C_NAVY,
                         align=PP_ALIGN.CENTER if ci in (2, 4, 5) else PP_ALIGN.LEFT, border_hex="1F3A5F")
    for ri, rdata in enumerate(rows):
        is_ours = (ri == 3)
        tbl.rows[ri + 1].height = Inches(0.66)
        bg = C_RED_PALE if is_ours else (C_BG_LIGHT if ri % 2 == 1 else C_WHITE)
        for ci, val in enumerate(rdata):
            style_table_cell(
                tbl.cell(ri + 1, ci), val, size=8.1,
                bold=(is_ours and ci in (0, 1, 5)) or (ci == 0),
                color=C_RED_DARK if (is_ours and ci in (0, 1, 5)) else C_TEXT,
                bg=bg, align=PP_ALIGN.CENTER if ci in (2, 4, 5) else PP_ALIGN.LEFT,
                border_hex="F6C8CA" if is_ours else "D9D9D9", pad_lr=0.05
            )

    # Bottom: 3 structural insight cards explaining "Why Text DLM?"
    cards = [
        ("为什么选 Masked DLM？", "全句双向语境 + 高效并行解掩码", C_NAVY, [
            "Mask-based DLM（如 Dream）与 MaskGIT 式 MGM 同源，天然擅长在完整序列条件下并行推断多个缺失位置。",
            "相较逐词 AR 解码，仅需 2 步置信度迭代解掩码即可完成整句语义 Token 恢复，兼顾速度与全局一致性。",
        ]),
        ("为什么用文本预训练初始化？", "极端声学毁损时的“以文补音”先验", C_RED, [
            "当强噪、硬削波或 4 级量化令音素几近淹没时，纯粹依赖声学统计的模型束手无策。",
            "Dream-v0-Instruct-7B 自带海量语言搭配与句法知识，为缺失语音提供可迁移的高维语义约束。",
        ]),
        ("为什么强调统一接口潜力？", "通向指令驱动的通用语音信号处理", C_NAVY, [
            "离散语义 Token + 文本指令 u 天然打通自然语言任务描述与底层语音信号处理。",
            "未来可在同一 DLM 底座上扩展增强、分离、目标说话人提取与语音编辑等统一任务。",
        ]),
    ]
    cw = (CONTENT_W - 0.36) / 3
    for i, (t, sub, col, bullets) in enumerate(cards):
        cx = MARGIN_X + i * (cw + 0.18)
        add_rect(slide, cx, 4.50, cw, 1.90, fill=C_WHITE, border=C_BORDER, border_pt=0.8)
        add_rect(slide, cx, 4.50, cw, 0.055, fill=col, border=None)
        add_textbox(slide, cx + 0.18, 4.66, cw - 0.36, 0.28, text=t, font_size=10.2, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, cx + 0.18, 4.94, cw - 0.36, 0.22, text=sub, font_size=7.9, bold=True, color=col, margin=(0, 0, 0, 0))
        add_rect(slide, cx + 0.18, 5.20, cw - 0.36, 0.012, fill=C_BORDER, border=None)
        tb = add_textbox(slide, cx + 0.18, 5.30, cw - 0.36, 0.98, margin=(0, 0, 0, 0))
        for j, b in enumerate(bullets):
            add_rich_para(tb.text_frame, [("▸ ", 8.1, True, col), (b, 8.0, False, C_TEXT)],
                          first=(j == 0), line_spacing=1.24, space_after=5)


def build_slide_05_overview(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="两阶段解耦总览：语义修复专注内容，流匹配重建锁住音色",
        subtitle="Stage 1 在 16 kHz 紧凑语义空间纠错补漏，Stage 2 在 24 kHz 连续梅尔空间联合退化声学参考重建高清波形",
        page_num=5,
        chapter_idx=1,
        viewpoint_label="架构精髓｜",
        viewpoint_text="“职责严格正交”彻底解开耦合死结：语义 Token 只管“说了什么”，原始 24 kHz 退化梅尔 M 只管“是谁在说、声学环境如何”。",
    )

    # Top wide original Fig 1
    add_image_fit(
        slide, FIG_DIR / "fig1_timuse_overview.png",
        MARGIN_X, 1.14, CONTENT_W, 3.74,
        pad=0.06, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="图 1（论文原图）：TIMUSE 两阶段总体架构——左侧为冻结 Whisper Encoder + 可学习层权重 + LoRA Dream-7B 掩码语义修复；右侧为 CFM（Token-Only CFG）+ 冻结 BigVGAN 24 kHz 声学重建。",
        caption_h=0.25, caption_size=7.3,
    )

    # Bottom 3 summary cards: Stage 1 | Stage 2 | Efficiency
    cw = (CONTENT_W - 0.36) / 3
    cards = [
        ("Stage 1 · 语义修复（16 kHz）", C_NAVY, "C(y) + u + z_t  →  ẑ (S³ @ 50Hz)",
         "将 16 kHz 退化语音输入冻结 Whisper large-v3 编码器（全层可学习加权），与可选文本指令 u 一并送入 LoRA 微调的 Dream-v0-Instruct-7B，2 步迭代解掩码恢复干净 S³ 语义 Token ẑ。"),
        ("Stage 2 · 声学重建（24 kHz）", C_RED, "ẑ + M=Mel(y)  →  M̂  →  x̂ (24 kHz)",
         "在连续梅尔域微调 SenSE CFM，同时条件化于干净语义 ẑ 与原始 24 kHz 退化梅尔 M；采样采用 8 步 Token-Only CFG（γ=0.5），再经冻结 BigVGAN 声码器输出高保真波形。"),
        ("端到端训练与推理特征", C_NAVY, "RTF = 0.104 (RTX 5090 GPU)",
         "两个阶段解耦训练：语义恢复训练期间 CFM 与 BigVGAN 保持完全冻结；推理仅需“2 步掩码 + 8 步流匹配”，远快于传统几十步扩散采样，达到准实时增强吞吐。"),
    ]
    for i, (ttl, col, eq, desc) in enumerate(cards):
        cx = MARGIN_X + i * (cw + 0.18)
        cy, ch = 5.02, 1.40
        add_rect(slide, cx, cy, cw, ch, fill=C_RED_PALE if i == 1 else C_BG_LIGHT,
                 border=C_RED_MID if i == 1 else C_BORDER, border_pt=0.8)
        add_rect(slide, cx, cy, 0.06, ch, fill=col, border=None)
        add_textbox(slide, cx + 0.16, cy + 0.10, cw - 0.30, 0.24, text=ttl, font_size=9.2, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, cx + 0.16, cy + 0.37, cw - 0.30, 0.22, text=eq, font_size=7.6, bold=True, color=C_BLACK, font_name=FONT_MONO, margin=(0, 0, 0, 0))
        add_textbox(slide, cx + 0.16, cy + 0.64, cw - 0.30, 0.68, text=desc, font_size=7.7, color=C_TEXT, line_spacing=1.22, margin=(0, 0, 0, 0))


def build_slide_06_stage1(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="阶段一核心：多层 Whisper 融合与 Dream-7B LoRA 掩码建模",
        subtitle="冻结 7B 文本 DLM 骨干仅训练 ~162M 参数，用有界余弦掩码调度 + 混合跨度腐化训练双向语义恢复器",
        page_num=6,
        chapter_idx=1,
        viewpoint_label="关键设计｜",
        viewpoint_text="弃用单一末层特征改用全层 Softmax 加权，配合 10% 全掩码训练与随机+连续跨度混合腐化，让模型既能修零散错词也能补长段缺失。",
    )

    # Left: 3 stacked technical blocks
    lx, lw = MARGIN_X, 5.85
    blocks = [
        ("1 · 多层退化语音条件编码 C(y)", C_NAVY, [
            "底座：冻结 Whisper large-v3 编码器（输入重采样至 16 kHz）。",
            "创新点（优于 SenSE 末层特征）：对全部编码层隐藏状态施加可学习的 Softmax 归一化标量权重混合。",
            "适配层：LayerNorm + 线性投影，对齐 Dream DLM 隐层维度，兼顾底层声学细节与高层语言抽象。",
        ]),
        ("2 · 目标词表与 LoRA 高效迁移", C_RED, [
            "语义目标 z₀：冻结单码本 S³ Tokenizer（4096 码字，50 tokens/s），紧凑且专精语音内容。",
            "冻结底座：Dream-v0-Instruct-7B 主体参数锁定不变，保留预训练文本双向先验。",
            "可训练预算：所有线性层挂载 LoRA（r=64, α=128, dropout=0.05）+ 新 S³ Embedding/Head + 条件投影器 ≈ 162M 参数。",
        ]),
        ("3 · 文本指令接口 u（通用任务扩展口）", C_NAVY, [
            "输入拼接序列：[ 文本指令 u | 语音条件 C(y) | 受损语义 z_t ]。",
            "训练期从退化感知修复模板随机采样；评测期统一使用固定通用增强指令，天然支持未来多任务指令控制。",
        ]),
    ]
    by_starts = [1.18, 2.90, 4.78]
    b_heights = [1.58, 1.74, 1.56]
    for (ttl, col, bullets), by, bh in zip(blocks, by_starts, b_heights):
        add_rect(slide, lx, by, lw, bh, fill=C_WHITE, border=C_BORDER, border_pt=0.8)
        add_rect(slide, lx, by, 0.06, bh, fill=col, border=None)
        add_textbox(slide, lx + 0.18, by + 0.11, lw - 0.34, 0.26, text=ttl, font_size=9.8, bold=True, color=col, margin=(0, 0, 0, 0))
        add_rect(slide, lx + 0.18, by + 0.40, lw - 0.36, 0.012, fill=C_BORDER, border=None)
        tb = add_textbox(slide, lx + 0.18, by + 0.50, lw - 0.34, bh - 0.60, margin=(0, 0, 0, 0))
        for j, b in enumerate(bullets):
            add_rich_para(tb.text_frame, [("▸ ", 8.2, True, col), (b, 8.1, False, C_TEXT)],
                          first=(j == 0), line_spacing=1.24, space_after=4.5)

    # Right: Eq (1)-(3) + 2-step unmasking schedule visual card
    rx = lx + lw + 0.24
    rw = CONTENT_W - lw - 0.24
    add_rect(slide, rx, 1.18, rw, 5.16, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.8)
    add_rect(slide, rx, 1.18, rw, 0.38, fill=C_NAVY, border=None)
    add_textbox(slide, rx + 0.16, 1.18, rw - 0.32, 0.38, text="连续时间离散掩码扩散训练与 2 步置信度推理（Eq. 1–3）",
                font_size=9.0, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    eqs = [
        ("Eq. (1) 有界余弦掩码调度",
         "t ~ U(0,1),  ρ(t) = ρ_min + (ρ_max − ρ_min)·sin(πt/2)",
         "边界设为 ρ_min = 0.15、ρ_max = 0.95；额外以 10% 概率直接采用全掩码输入，严格对齐推理起点。"),
        ("Eq. (2) 混合腐化算子（随机 + 连续跨度）",
         "z_t^i = [MASK] (i ∈ ℳ)  else  z₀^i",
         "同时混合随机 token 掩码与连续 span 掩码，使模型兼顾零散误听与整段内容丢包/淹没。"),
        ("Eq. (3) 掩码位置交叉熵目标",
         "ℒ = −E [ (1/|ℳ|) Σ_{i∈ℳ} log p_θ(z₀^i | z_t, C(y), u) ]",
         "仅在被掩蔽位置 ℳ 计算平均负对数似然梯度，聚焦未知语音语义的精确还原。"),
    ]
    for i, (lab, fm, d) in enumerate(eqs):
        ey = 1.72 + i * 1.12
        add_rect(slide, rx + 0.18, ey, rw - 0.36, 0.98, fill=C_WHITE, border=C_BORDER, border_pt=0.75)
        add_rect(slide, rx + 0.18, ey, 0.055, 0.98, fill=C_RED if i == 2 else C_NAVY, border=None)
        add_textbox(slide, rx + 0.32, ey + 0.08, rw - 0.56, 0.22, text=lab, font_size=8.4, bold=True,
                    color=C_RED_DARK if i == 2 else C_NAVY, margin=(0, 0, 0, 0))
        add_textbox(slide, rx + 0.32, ey + 0.32, rw - 0.56, 0.26, text=fm, font_size=8.2, bold=True,
                    color=C_BLACK, font_name=FONT_MONO, margin=(0, 0, 0, 0))
        add_textbox(slide, rx + 0.32, ey + 0.60, rw - 0.56, 0.32, text=d, font_size=7.5, color=C_SUB, line_spacing=1.18, margin=(0, 0, 0, 0))

    # Bottom right: 2-step iterative inference flow
    add_rect(slide, rx + 0.18, 5.10, rw - 0.36, 1.06, fill=C_RED_PALE, border=C_RED_MID, border_pt=0.8)
    add_textbox(slide, rx + 0.32, 5.19, rw - 0.60, 0.22, text="推理期：极简 2 步置信度迭代解掩码",
                font_size=8.6, bold=True, color=C_RED_DARK, margin=(0, 0, 0, 0))
    step_w = 1.62
    for si, (st, sd) in enumerate([
        ("初始化 t=0", "100% 全 [MASK] 序列"),
        ("第 1 步解掩码", "预测全部位置，线性提交最高置信度子集"),
        ("第 2 步定稿", "利用已提交双向上下文补全剩余全部 token"),
    ]):
        sx = rx + 0.32 + si * (step_w + 0.26)
        add_rect(slide, sx, 5.48, step_w, 0.56, fill=C_WHITE, border=C_RED_MID, border_pt=0.65)
        add_textbox(slide, sx + 0.06, 5.52, step_w - 0.12, 0.20, text=st, font_size=7.6, bold=True, color=C_RED_DARK, align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))
        add_textbox(slide, sx + 0.06, 5.72, step_w - 0.12, 0.28, text=sd, font_size=6.7, color=C_TEXT, align=PP_ALIGN.CENTER, line_spacing=1.10, margin=(0, 0, 0, 0))
        if si < 2:
            add_arrow_right(slide, sx + step_w + 0.04, 5.70, 0.18, 0.12, C_RED)


def build_slide_07_stage2_data(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="阶段二核心：Token-Only CFG 保音色，在线退化课程提鲁棒",
        subtitle="区别于完全无条件引导，空分支仅置空语义 Token 而保留原始退化梅尔 M，既拉高语义清晰度又杜绝音色漂移",
        page_num=7,
        chapter_idx=1,
        viewpoint_label="关键创新｜",
        viewpoint_text="Token-Only CFG（γ=0.5）让流匹配采样在“干净语义引导”与“原始声学锚定”之间实现精准平衡，再由 66:11:22 多语种配方与两阶段退化课程泛化全场景。",
    )

    # Left: Stage 2 CFM + Token-Only CFG
    lx, lw = MARGIN_X, 6.05
    add_rect(slide, lx, 1.18, lw, 5.20, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.8)
    add_rect(slide, lx, 1.18, lw, 0.38, fill=C_RED, border=None)
    add_textbox(slide, lx + 0.16, 1.18, lw - 0.32, 0.38, text="Stage 2：连续 Mel 流匹配 + Token-Only CFG（Eq. 4–5）",
                font_size=9.2, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    # Eq 4 & Eq 5 cards
    add_rect(slide, lx + 0.18, 1.72, lw - 0.36, 1.00, fill=C_WHITE, border=C_BORDER, border_pt=0.75)
    add_textbox(slide, lx + 0.32, 1.81, lw - 0.60, 0.22, text="Eq. (4) 连续梅尔域条件流匹配（基于 SenSE CFM 微调）",
                font_size=8.4, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    add_textbox(slide, lx + 0.32, 2.08, lw - 0.60, 0.26, text="M = Mel(y),   M̂ = CFM(ẑ, M)   →   BigVGAN(M̂) → 24 kHz 波形",
                font_size=8.3, bold=True, color=C_BLACK, font_name=FONT_MONO, margin=(0, 0, 0, 0))
    add_textbox(slide, lx + 0.32, 2.38, lw - 0.60, 0.26, text="ẑ 提供修复后的干净语言内容；原始 24 kHz 退化梅尔 M 提供说话人音色与声学线索。",
                font_size=7.6, color=C_SUB, margin=(0, 0, 0, 0))

    add_rect(slide, lx + 0.18, 2.86, lw - 0.36, 1.56, fill=C_RED_PALE, border=C_RED_MID, border_pt=0.8)
    add_textbox(slide, lx + 0.32, 2.95, lw - 0.60, 0.22, text="Eq. (5) Token-Only Classifier-Free Guidance（γ = 0.5，8 步采样）",
                font_size=8.4, bold=True, color=C_RED_DARK, margin=(0, 0, 0, 0))
    add_textbox(slide, lx + 0.32, 3.22, lw - 0.60, 0.44,
                text="v_c = v_ϕ(m_τ, τ | ẑ, M)      v_∅ = v_ϕ(m_τ, τ | ∅, M)\nṽ   = v_c + γ · (v_c − v_∅)    [ γ = 0.5 ]",
                font_size=8.4, bold=True, color=C_BLACK, font_name=FONT_MONO, line_spacing=1.35, margin=(0, 0, 0, 0))
    add_textbox(slide, lx + 0.32, 3.76, lw - 0.60, 0.54,
                text="注意对比：传统完全无条件 CFG 会同时丢弃 ẑ 和 M，容易偏离原音色；TIMUSE 的空分支仅置空语义 ẑ、完整保留退化声学 M，从而只放大“清晰内容”方向而不损失声学锚定。",
                font_size=7.8, color=C_TEXT, line_spacing=1.22, margin=(0, 0, 0, 0))

    # Mini comparison cards: Standard CFG vs Token-Only CFG
    add_rect(slide, lx + 0.18, 4.58, (lw - 0.48) / 2, 1.60, fill=C_WHITE, border=C_BORDER, border_pt=0.75)
    add_textbox(slide, lx + 0.30, 4.68, 2.5, 0.22, text="传统全无条件 CFG", font_size=8.4, bold=True, color=C_SUB, margin=(0, 0, 0, 0))
    add_textbox(slide, lx + 0.30, 4.94, 2.5, 0.24, text="v_∅ = v_ϕ(m_τ, τ | ∅, ∅)", font_size=7.6, color=C_MUTED, font_name=FONT_MONO, margin=(0, 0, 0, 0))
    add_textbox(slide, lx + 0.30, 5.26, 2.55, 0.80,
                text="• 语义与退化声学被同时推远；\n• 过度引导易产生音色漂移与人工合成伪影；\n• 仅适用于自由 TTS，不利于高保真 USE。",
                font_size=7.6, color=C_TEXT, line_spacing=1.24, margin=(0, 0, 0, 0))

    cx2 = lx + 0.30 + (lw - 0.48) / 2
    add_rect(slide, cx2, 4.58, (lw - 0.48) / 2, 1.60, fill=C_WHITE, border=C_RED, border_pt=0.95)
    add_textbox(slide, cx2 + 0.12, 4.68, 2.5, 0.22, text="TIMUSE Token-Only CFG", font_size=8.4, bold=True, color=C_RED_DARK, margin=(0, 0, 0, 0))
    add_textbox(slide, cx2 + 0.12, 4.94, 2.5, 0.24, text="v_∅ = v_ϕ(m_τ, τ | ∅, M)", font_size=7.6, color=C_RED, font_name=FONT_MONO, margin=(0, 0, 0, 0))
    add_textbox(slide, cx2 + 0.12, 5.26, 2.55, 0.80,
                text="• 两分支均锚定同一原始退化梅尔 M；\n• 差值项 (v_c − v_∅) 纯粹提取语义增强增益；\n• 同步抬升 CAcc、OVRL 与 SpkSim。",
                font_size=7.6, color=C_TEXT, line_spacing=1.24, margin=(0, 0, 0, 0))

    # Right: Dataset mixture + Two-stage online degradation curriculum
    rx = lx + lw + 0.24
    rw = CONTENT_W - lw - 0.24
    add_rect(slide, rx, 1.18, rw, 2.52, fill=C_WHITE, border=C_BORDER, border_pt=0.8)
    add_rect(slide, rx, 1.18, rw, 0.38, fill=C_NAVY, border=None)
    add_textbox(slide, rx + 0.16, 1.18, rw - 0.32, 0.38, text="多语种语料与 66 : 11 : 22 平衡采样配方",
                font_size=9.2, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    # Horizontal stacked ratio bar
    bar_x, bar_y, bar_w = rx + 0.20, 1.72, rw - 0.40
    segs = [("EN 66% (~900h)", 0.66, C_NAVY), ("ZH 11% (62h)", 0.12, C_RED), ("MLS 22% (~6kh)", 0.22, C_MUTED)]
    cur = bar_x
    for lbl, frac, col in segs:
        sw = bar_w * frac
        add_rect(slide, cur, bar_y, sw, 0.34, fill=col, border=C_WHITE, border_pt=1.0)
        add_textbox(slide, cur, bar_y, sw, 0.34, text=lbl, font_size=7.0 if frac > 0.15 else 6.1,
                    bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        cur += sw

    tb = add_textbox(slide, rx + 0.20, 2.20, rw - 0.40, 1.38, margin=(0, 0, 0, 0))
    for j, (h, b) in enumerate([
        ("英文清洁语料（~900h）：", "LibriTTS-R、DNS5（朗读/情绪/VocalSet）、VCTK、URGENT2026（SeniorTalk/EARS）、ESD、LJSpeech、Expresso。"),
        ("中文（62h）与其他（~6kh）：", "AISHELL-3 与 MLS（非英语）；按固定比例采样，避免 MLS 淹没中英能力。"),
        ("噪声与混响（378h 噪声）：", "DNS5、FSD50K（去人声）、WHAM!、DEMAND、MusicCaps + OpenSLR SLR26/28 RIR。"),
    ]):
        add_rich_para(tb.text_frame, [("▪ ", 7.8, True, C_NAVY), (h, 7.8, True, C_BLACK), (b, 7.7, False, C_TEXT)],
                      first=(j == 0), line_spacing=1.24, space_after=5)

    # Bottom right: Two-stage online degradation curriculum
    add_rect(slide, rx, 3.86, rw, 2.52, fill=C_WHITE, border=C_BORDER, border_pt=0.8)
    add_rect(slide, rx, 3.86, rw, 0.38, fill=C_NAVY, border=None)
    add_textbox(slide, rx + 0.16, 3.86, rw - 0.32, 0.38, text="两阶段在线场景退化训练课程（Batch=16, 最长 10 s）",
                font_size=9.1, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    st_w = (rw - 0.54) / 2
    for si, (ttl, lr, steps, desc, col) in enumerate([
        ("Stage 1 · 均衡日常退化", "Peak LR: 5×10⁻⁵", "50k Updates",
         "按真实场景（身份/环境/设备/通信）在线合成平衡退化：噪声、混响、限带、低通、动态 EQ、麦克风效应。", C_NAVY),
        ("Stage 2 · 极端复合畸变", "Peak LR: 1×10⁻⁵", "100k Updates",
         "大幅提升严重通信损伤与多效应复合退化比例：强丢包、低码率编解码、硬削波及叠加恶劣信噪比。", C_RED),
    ]):
        sx = rx + 0.20 + si * (st_w + 0.14)
        add_rect(slide, sx, 4.40, st_w, 1.48, fill=C_RED_PALE if si == 1 else C_NAVY_PALE,
                 border=C_RED_MID if si == 1 else C_NAVY_BORDER, border_pt=0.8)
        add_rect(slide, sx, 4.40, st_w, 0.05, fill=col, border=None)
        add_textbox(slide, sx + 0.12, 4.52, st_w - 0.24, 0.24, text=ttl, font_size=8.4, bold=True, color=col, margin=(0, 0, 0, 0))
        add_pill(slide, sx + 0.12, 4.80, 1.15, 0.21, steps, fg=C_WHITE, bg=col, border=col, font_size=6.8)
        add_textbox(slide, sx + 1.34, 4.80, st_w - 1.46, 0.21, text=lr, font_size=6.8, color=C_SUB, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_textbox(slide, sx + 0.12, 5.08, st_w - 0.24, 0.72, text=desc, font_size=7.4, color=C_TEXT, line_spacing=1.22, margin=(0, 0, 0, 0))

    add_textbox(slide, rx + 0.20, 5.98, rw - 0.40, 0.30,
                text="公平控制：所有消融与对比中的语义 Token 变体均共享同一微调 CFM 检查点，确保性能差异纯粹来自语义建模设计。",
                font_size=7.3, color=C_SUB, line_spacing=1.18, margin=(0, 0, 0, 0))


def build_slide_08_table1(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="URGENT 2026 系统级大考：离散范式确立质量—保真新前沿",
        subtitle="Track 1 非盲测试集 1023 条多语种样本（OWSM-v3.1-EBF 算 CAcc，RawNet3 算 SpkSim），对比公开官方权重",
        page_num=8,
        chapter_idx=2,
        viewpoint_label="实证结论｜",
        viewpoint_text="TIMUSE 在离散组 5/6 指标登顶，且 BAK 4.093 / OVRL 3.225 / NISQA 4.042 位列全场（含连续域）第一；同时客观看到与连续域 UniPASE 的保真上限差。",
    )

    add_image_fit(
        slide, FIG_DIR / "chart_urgent_tradeoff.png",
        MARGIN_X, 1.18, 6.50, 5.18,
        pad=0.05, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="图：Table 1 可视化 — 上为 OVRL vs CAcc 分布（气泡大小∝SpkSim），下为 NISQA 感知质量对比。",
        caption_h=0.24, caption_size=7.1,
    )

    rx = MARGIN_X + 6.70
    rw = CONTENT_W - 6.70
    add_textbox(slide, rx, 1.18, rw, 0.26, text="表 1：URGENT 2026 官方权重系统级对比（↑ 越高越好）",
                font_size=8.9, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))

    headers = ["系统（类别）", "SIG", "BAK", "OVRL", "NISQA", "CAcc%", "SpkSim"]
    rows = [
        ["BSRNN-Flow (连)", "3.268", "3.866", "2.931", "3.236", "78.91", "0.694"],
        ["UniPASE (连)", "3.443", "3.991", "3.134", "3.952", "86.85", "0.720"],
        ["Sidon-v0.1 (连)", "3.351", "3.987", "3.051", "3.377", "76.33", "0.507"],
        ["AnyEnhance (离)", "3.162", "3.980", "2.877", "3.189", "53.51", "0.451"],
        ["Metis-SE (离)", "3.481", "3.978", "3.168", "3.901", "74.80", "0.511"],
        ["LLaSE-G1 (离)", "3.172", "3.841", "2.833", "3.068", "61.23", "0.460"],
        ["UniSE (离)", "3.508", "3.991", "3.196", "3.730", "59.22", "0.508"],
        ["SenSE (离)", "3.382", "4.054", "3.133", "3.707", "80.46", "0.592"],
        ["TIMUSE (本文)", "3.477", "4.093", "3.225", "4.042", "80.61", "0.640"],
    ]
    tbl_sh = slide.shapes.add_table(len(rows) + 1, 7, Inches(rx), Inches(1.48), Inches(rw), Inches(3.15))
    tbl = tbl_sh.table
    cw_t = [1.55, 0.67, 0.67, 0.70, 0.70, 0.70, 0.683]
    for ci, w in enumerate(cw_t):
        tbl.columns[ci].width = Inches(w)

    tbl.rows[0].height = Inches(0.35)
    for ci, h in enumerate(headers):
        style_table_cell(tbl.cell(0, ci), h, size=7.4, bold=True, color=C_WHITE, bg=C_NAVY,
                         align=PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER, border_hex="1F3A5F", pad_lr=0.025)
    for ri, rdata in enumerate(rows):
        is_ours = (ri == len(rows) - 1)
        is_cont = (ri < 3)
        tbl.rows[ri + 1].height = Inches(0.31)
        bg = C_RED_PALE if is_ours else (C_NAVY_PALE if is_cont else (C_BG_LIGHT if ri % 2 == 1 else C_WHITE))
        for ci, val in enumerate(rdata):
            bold_c = is_ours and ci in (0, 2, 3, 4, 5, 6)
            col_c = C_RED_DARK if (is_ours and ci in (0, 2, 3, 4, 5, 6)) else (C_NAVY if (ri == 1 and ci in (5, 6)) else C_TEXT)
            style_table_cell(tbl.cell(ri + 1, ci), val, size=7.3, bold=bold_c or (ri == 1 and ci in (5, 6)),
                             color=col_c, bg=bg, align=PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER,
                             border_hex="F6C8CA" if is_ours else "D9D9D9", pad_lr=0.022)

    # Analytical insight box below table (1.48+3.15=4.63)
    add_rect(slide, rx, 4.78, rw, 1.56, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.8)
    add_rect(slide, rx, 4.78, 0.06, 1.56, fill=C_NAVY, border=None)
    add_textbox(slide, rx + 0.18, 4.88, rw - 0.30, 0.24, text="客观解读：离散优势与连续差距并存",
                font_size=8.7, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    tb = add_textbox(slide, rx + 0.18, 5.14, rw - 0.30, 1.12, margin=(0, 0, 0, 0))
    for j, (h, b) in enumerate([
        ("相对最佳离散竞品：", "BAK +0.039、OVRL +0.029、NISQA +0.141、CAcc +0.15pp、SpkSim +0.048；仅 SIG 略低于 UniSE (3.508) 与 Metis-SE (3.481)。"),
        ("诚实看待连续域上限：", "UniPASE 仍保有更高 CAcc (86.85) 与 SpkSim (0.720)，说明离散码本重合成仍存在信息损耗底噪——这也是后文思必驰选择“解耦参考”而非直喂 ASR 的根本原因。"),
    ]):
        add_rich_para(tb.text_frame, [("▸ ", 7.6, True, C_RED), (h, 7.6, True, C_BLACK), (b, 7.5, False, C_TEXT)],
                      first=(j == 0), line_spacing=1.22, space_after=4)


def build_slide_09_table2(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="控变量公平对决：AATC 2025 与 URGENT 2026 斩获 12/12 全胜",
        subtitle="排除训练数据规模与退化配方差异：全部离散模型共享同一在线两阶段数据集并严格训练 150k 步（相同 batch）",
        page_num=9,
        chapter_idx=2,
        viewpoint_label="归因实证｜",
        viewpoint_text="在完全对齐数据与算力预算后，TIMUSE 在双基准 12 项指标全部第一：内容准确率大幅跃升的同时，音色相似度与感知质量同步领先。",
    )

    # Top: Wide matplotlib 3-panel controlled comparison chart
    add_image_fit(
        slide, FIG_DIR / "chart_controlled_comparison.png",
        MARGIN_X, 1.16, CONTENT_W, 2.94,
        pad=0.05, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="图：Table 2 可视化 — 同配方 150k 步公平对比下，TIMUSE 在感知质量（OVRL）、内容准确（pCAcc/CAcc）与音色保真（SpkSim）全面拉开身位。",
        caption_h=0.22, caption_size=7.1,
    )

    # Bottom: Native full Table 2
    add_textbox(slide, MARGIN_X, 4.18, 9.0, 0.24, text="表 2：双基准控变量完整数值（AATC 2025: 300 条中英对 / 伪真值 pCAcc；URGENT 2026: 1023 条多语种对）",
                font_size=8.6, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))

    headers = ["方法", "SIG↑", "BAK↑", "OVRL↑", "NISQA↑", "pCAcc%↑", "SpkSim↑",
               "SIG↑", "BAK↑", "OVRL↑", "NISQA↑", "CAcc%↑", "SpkSim↑"]
    sub_rows = [
        ["AnyEnhance", "3.331", "4.069", "3.082", "3.696", "71.22", "0.538", "3.287", "3.947", "2.990", "3.237", "63.31", "0.463"],
        ["UDSE", "3.169", "4.001", "2.924", "3.300", "71.62", "0.509", "3.036", "3.835", "2.738", "2.736", "61.71", "0.428"],
        ["SenSE", "3.416", "4.067", "3.164", "3.981", "66.95", "0.543", "3.392", "4.010", "3.128", "3.860", "74.81", "0.523"],
        ["TIMUSE (Ours)", "3.513", "4.148", "3.285", "4.216", "79.08", "0.683", "3.477", "4.093", "3.225", "4.042", "80.61", "0.640"],
        ["较次优提升", "+0.097", "+0.079", "+0.121", "+0.235", "+7.46pp", "+0.140", "+0.085", "+0.083", "+0.097", "+0.182", "+5.80pp", "+0.117"],
    ]

    # Small benchmark banner strip above header to cleanly label AATC vs URGENT
    col_w = [1.45] + [0.91] * 12
    col_w[-1] = CONTENT_W - 1.45 - 0.91 * 11
    add_rect(slide, MARGIN_X + col_w[0], 4.44, sum(col_w[1:7]), 0.24, fill=C_NAVY, border=C_WHITE, border_pt=0.5)
    add_textbox(slide, MARGIN_X + col_w[0], 4.44, sum(col_w[1:7]), 0.24, text="AATC 2025（中英真实/复合退化）",
                font_size=7.6, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_rect(slide, MARGIN_X + sum(col_w[:7]), 4.44, sum(col_w[7:]), 0.24, fill=C_RED, border=C_WHITE, border_pt=0.5)
    add_textbox(slide, MARGIN_X + sum(col_w[:7]), 4.44, sum(col_w[7:]), 0.24, text="URGENT 2026（多语种 Track 1）",
                font_size=7.6, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    tbl_sh = slide.shapes.add_table(6, 13, Inches(MARGIN_X), Inches(4.68), Inches(CONTENT_W), Inches(1.76))
    tbl = tbl_sh.table
    for ci, w in enumerate(col_w):
        tbl.columns[ci].width = Inches(w)

    tbl.rows[0].height = Inches(0.29)
    for ci, h in enumerate(headers):
        style_table_cell(tbl.cell(0, ci), h, size=7.2, bold=True, color=C_WHITE,
                         bg=C_NAVY if ci < 7 else C_RED_DARK,
                         align=PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER, border_hex="FFFFFF", pad_lr=0.02)

    for ri, rdata in enumerate(sub_rows):
        is_ours = (ri == 3)
        is_delta = (ri == 4)
        tbl.rows[ri + 1].height = Inches(0.294)
        bg = C_RED_PALE if is_ours else (C_GREEN_BG if is_delta else (C_BG_LIGHT if ri % 2 == 1 else C_WHITE))
        for ci, val in enumerate(rdata):
            fg = C_RED_DARK if is_ours else (C_GREEN_TXT if is_delta else C_TEXT)
            style_table_cell(tbl.cell(ri + 1, ci), val, size=7.3,
                             bold=(is_ours or is_delta or ci == 0), color=fg, bg=bg,
                             align=PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER,
                             border_hex="F6C8CA" if is_ours else "D9D9D9", pad_lr=0.02)


def build_slide_10_ablation_fig2(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="消融层级与退化分析：极端失真下文本先验释放定向红利",
        subtitle="严格锁定 ~162M 可训练参数与同一 CFM，逐项剥离 token 类型、建模范式与文本 DLM 初始化三大设计变量",
        page_num=10,
        chapter_idx=2,
        viewpoint_label="核心发现｜",
        viewpoint_text="语义 Token（+9.33pp）与掩码生成 MGM（+5.99pp）驱动整体跃升；文本 DLM 初始化（+1.78pp）则在重度退化下精准爆发内容恢复红利。",
    )

    # Left: Chart ablation hierarchy + Table 3 mini insight stack
    lx, lw = MARGIN_X, 5.95
    add_image_fit(
        slide, FIG_DIR / "chart_ablation_hierarchy.png",
        lx, 1.18, lw, 3.05,
        pad=0.05, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="图：Table 3 严格 162M 同预算消融（URGENT 2026）。声学 Token 对照组采用单码本 WavTokenizer-large (24 kHz)。",
        caption_h=0.23, caption_size=7.0,
    )

    # 3 hierarchy cards under left chart
    h_cards = [
        ("第 1 层贡献 · 语义 Token > 声学 Token", "−9.33 pp CAcc / −0.143 SpkSim（换回声学时）",
         "决定性变量：把语言内容与细粒度声学解耦，大幅降低序列建模负担，避免音色崩塌。", C_RED),
        ("第 2 层贡献 · MGM 双向 > AR 单向", "+5.99 pp CAcc / +0.031 SpkSim / +0.034 OVRL",
         "架构红利：完整句可见下，双向上下文掩码预测全面压制类似 SenSE 的单向自回归。", C_NAVY),
        ("第 3 层贡献 · 文本 DLM 初始化", "+1.78 pp CAcc（OVRL 3.225 vs 3.228 基本持平）",
         "定向增效：不改变声学上限，专精在声学证据严重丢失时调用语言先验抢救内容。", C_RED_DARK),
    ]
    for i, (t, stat, body, col) in enumerate(h_cards):
        cy = 4.35 + i * 0.70
        add_rect(slide, lx, cy, lw, 0.62, fill=C_WHITE if i == 1 else C_RED_PALE,
                 border=C_NAVY_BORDER if i == 1 else C_RED_MID, border_pt=0.7)
        add_rect(slide, lx, cy, 0.055, 0.62, fill=col, border=None)
        tb = add_textbox(slide, lx + 0.14, cy + 0.05, lw - 0.24, 0.52, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_rich_para(tb.text_frame, [(f"{t}  ", 8.0, True, col), (stat, 7.6, True, C_BLACK)],
                      first=True, line_spacing=1.10, space_after=1.5)
        add_rich_para(tb.text_frame, [(body, 7.4, False, C_TEXT)], line_spacing=1.12, space_after=0)

    # Right: Original Fig 2 cropped from PDF p.4 + severity analysis
    rx = lx + lw + 0.22
    rw = CONTENT_W - lw - 0.22
    add_image_fit(
        slide, FIG_DIR / "fig2_cer_gains_severity.png",
        rx, 1.18, rw, 3.92,
        pad=0.06, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="图 2（论文原图）：文本初始化带来的 ΔCER 增益（无预训练 CER − TIMUSE CER，百分点，误差棒为 95% 配对 bootstrap 置信区间）。",
        caption_h=0.28, caption_size=7.0,
    )

    add_rect(slide, rx, 5.18, rw, 1.20, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.8)
    add_textbox(slide, rx + 0.16, 5.27, rw - 0.32, 0.22, text="读图要点：何时“以文补音”最强？",
                font_size=8.6, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    add_textbox(slide, rx + 0.16, 5.51, rw - 0.32, 0.80,
                text="• 轻度退化（20 dB、12 kHz、1–3% 削波）95% CI 跨越 0 线，收益不显著；\n• 一旦进入重度失真——SNR −5 dB、2 kHz 极低采样（ΔCER > 3 pp）、4 级 μ-law 量化（> 3 pp）、27% 硬削波、40% 丢包与强混响——文本先验优势单调飙升且统计显著。",
                font_size=7.7, color=C_TEXT, line_spacing=1.24, margin=(0, 0, 0, 0))


def build_slide_11_aispeech(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="思必驰工业落地：轻量化 Dream-GSR 解耦防幻觉赋能 ASR 榜首",
        subtitle="在 AISpeech/aispeech-ASR-pro-1212-hf（20.39B）中，严禁生成式音频直接解码，而将其作为低信噪比第三声学参考流形",
        page_num=11,
        chapter_idx=2,
        viewpoint_label="工程典范｜",
        viewpoint_text="直面“生成式增强虽好听但易产生 ASR 幻觉”的行业痛点，用 Tri-Token READ 解耦融合收获全部抗噪红利且清洁语音 0.00s 零开销。",
        footer_source="来源：AISpeech/aispeech-ASR-pro-1212-hf Technical Report 及 Open ASR Leaderboard (2026-12)",
    )

    # Top architecture flow: Left TIMUSE -> Middle Dream-GSR native162m -> Right Tri-Token READ
    y0 = 1.24
    # Box 1: Academic TIMUSE
    b1w = 2.85
    add_rect(slide, MARGIN_X, y0, b1w, 2.75, fill=C_BG_LIGHT, border=C_BORDER_STRONG, border_pt=0.85)
    add_rect(slide, MARGIN_X, y0, b1w, 0.38, fill=C_NAVY, border=None)
    add_textbox(slide, MARGIN_X + 0.1, y0, b1w - 0.2, 0.38, text="学术原型 · TIMUSE",
                font_size=9.2, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_textbox(slide, MARGIN_X + 0.16, y0 + 0.54, b1w - 0.32, 2.00,
                text="• 底座：Dream-v0-Instruct-7B + LoRA (162M)\n\n• 特点：文本先验强，但 7B 权重显存占用较大\n\n• 目标：高感知通用增强（URGENT OVRL 3.225）",
                font_size=8.0, color=C_TEXT, line_spacing=1.28, margin=(0, 0, 0, 0))

    add_arrow_right(slide, MARGIN_X + b1w + 0.12, y0 + 1.28, 0.28, 0.18, C_NAVY)

    # Box 2: Distilled / Native lightweight Dream-GSR
    x2 = MARGIN_X + b1w + 0.52
    b2w = 3.55
    add_rect(slide, x2, y0, b2w, 2.75, fill=C_NAVY_PALE, border=C_NAVY, border_pt=1.0)
    add_rect(slide, x2, y0, b2w, 0.38, fill=C_NAVY, border=None)
    add_textbox(slide, x2 + 0.1, y0, b2w - 0.2, 0.38, text="生产轻量化 · Dream-GSR native162m",
                font_size=9.0, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_textbox(slide, x2 + 0.16, y0 + 0.52, b2w - 0.32, 2.05,
                text="• 161.6M NativeAudioDLM（摆脱 7B 显存瓶颈）\n\n• Whisper-large-v3 编码器 + SenSE CFM DiT + BigVGAN 24 kHz\n\n• 纯 PyTorch 推理仅占 3.21 GiB 显存\n\n• 触发条件：仅 snr_tfg < 5.0 dB 按需唤醒",
                font_size=8.0, color=C_TEXT, line_spacing=1.24, margin=(0, 0, 0, 0))

    add_arrow_right(slide, x2 + b2w + 0.12, y0 + 1.28, 0.28, 0.18, C_RED)

    # Box 3: Decoupled Tri-Token READ
    x3 = x2 + b2w + 0.52
    b3w = CONTENT_W - (x3 - MARGIN_X)
    add_rect(slide, x3, y0, b3w, 2.75, fill=C_RED_PALE, border=C_RED, border_pt=1.1)
    add_rect(slide, x3, y0, b3w, 0.38, fill=C_RED, border=None)
    add_textbox(slide, x3 + 0.1, y0, b3w - 0.2, 0.38, text="核心架构创新 · 解耦式 Tri-Token READ",
                font_size=9.0, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_rect(slide, x3 + 0.20, y0 + 0.56, b3w - 0.40, 0.48, fill=C_WHITE, border=C_RED_MID, border_pt=0.75)
    add_textbox(slide, x3 + 0.24, y0 + 0.56, b3w - 0.48, 0.48,
                text="0.35 · orig  +  0.40 · RE-USE  +  0.25 · Dream-GSR",
                font_size=8.9, bold=True, color=C_RED_DARK, font_name=FONT_MONO,
                align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_textbox(slide, x3 + 0.20, y0 + 1.18, b3w - 0.40, 1.40,
                text="▸ 判别式增强（nvidia/RE-USE、TF-GridNetV3）负责生成 ASR 解码候选。\n▸ 生成式 Dream-GSR 严禁解码成文本候选，彻底杜绝码本重合成幻觉污染。\n▸ 仅作为“第三声学参考流形”参与 READ 逆向打分，稳固极噪谐波与音素边界。",
                font_size=8.0, color=C_TEXT, line_spacing=1.30, margin=(0, 0, 0, 0))

    # Middle contrast strip: Wrong vs Right usage
    add_rect(slide, MARGIN_X, 4.18, (CONTENT_W - 0.24) / 2, 0.86, fill=C_BG_GRAY, border=C_BORDER, border_pt=0.75)
    add_textbox(slide, MARGIN_X + 0.16, 4.26, 5.6, 0.22, text="✗ 常见误区：直接把生成式增强音频送给 ASR 解码",
                font_size=8.6, bold=True, color=C_SUB, margin=(0, 0, 0, 0))
    add_textbox(slide, MARGIN_X + 0.16, 4.52, 5.7, 0.44,
                text="离散重合成存在码本瓶颈底噪，且语言先验可能“听错补错”产生流畅幻觉，反而在中等信噪比下推高真实 WER。",
                font_size=7.9, color=C_TEXT, line_spacing=1.20, margin=(0, 0, 0, 0))

    rx_s = MARGIN_X + (CONTENT_W - 0.24) / 2 + 0.24
    add_rect(slide, rx_s, 4.18, (CONTENT_W - 0.24) / 2, 0.86, fill=C_GREEN_BG, border=C_GREEN_TXT, border_pt=0.75)
    add_textbox(slide, rx_s + 0.16, 4.26, 5.6, 0.22, text="✓ 思必驰正解：只借其声学参考流形给 READ 验音",
                font_size=8.6, bold=True, color=C_GREEN_TXT, margin=(0, 0, 0, 0))
    add_textbox(slide, rx_s + 0.16, 4.52, 5.7, 0.44,
                text="把“判别式前端（保真解码）”与“生成式前端（参考打分）”严格解耦，既利用强谐波修复，又保证输出文本零幻觉风险。",
                font_size=7.9, color=C_TEXT, line_spacing=1.20, margin=(0, 0, 0, 0))

    # Bottom 4 KPI cards
    stats = [
        ("3.21 GiB", "native162m 显存占用", "纯 PyTorch 部署，轻量高效", C_NAVY),
        ("6.26% → 6.24%", "URGENT2024 净降错", "高难度噪声集验证零幻觉收益", C_RED),
        ("−7 errors", "GigaSpeech-Cleaned", "难例精确纠错（无回归）", C_NAVY),
        ("0.00 s", "清洁语音额外延迟", "仅 SNR < 5 dB 条件触发", C_RED),
    ]
    sw = (CONTENT_W - 0.45) / 4
    for i, (val, lab, sub, col) in enumerate(stats):
        sx = MARGIN_X + i * (sw + 0.15)
        add_rect(slide, sx, 5.22, sw, 1.14, fill=C_WHITE, border=C_BORDER, border_pt=0.8)
        add_rect(slide, sx, 5.22, sw, 0.05, fill=col, border=None)
        add_textbox(slide, sx + 0.14, 5.36, sw - 0.28, 0.34, text=val, font_size=15.8, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, sx + 0.14, 5.74, sw - 0.28, 0.22, text=lab, font_size=8.4, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, sx + 0.14, 5.98, sw - 0.28, 0.26, text=sub, font_size=7.5, color=C_SUB, margin=(0, 0, 0, 0))


def build_slide_12_roadmap(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="方法边界、算力权衡与三阶段通用语音信号处理演进路线",
        subtitle="客观看待 7B 底座成本、非流式约束与离散码本上限，规划从专用语音修复到统一指令模型的演进路径",
        page_num=12,
        chapter_idx=2,
        viewpoint_label="总结启示｜",
        viewpoint_text="TIMUSE 的真正历史价值不止于刷新增强榜单，更在于验证了“文本扩散语言模型（DLM）”作为统一语音处理基座的可行性。",
    )

    # Left: 3 core limitations
    lx, lw = MARGIN_X, 5.55
    add_rect(slide, lx, 1.18, lw, 5.20, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.8)
    add_rect(slide, lx, 1.18, lw, 0.38, fill=C_NAVY, border=None)
    add_textbox(slide, lx + 0.16, 1.18, lw - 0.32, 0.38, text="客观局限与工程权衡（落地必评估）",
                font_size=9.4, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    lims = [
        ("1", "7B 冻结底座显存与部署门槛",
         "虽然 LoRA 仅训练 ~162M 参数，但前向推理仍需驻留 Dream-v0-Instruct-7B 主体权重及 Whisper large-v3 编码器；在端侧或高并发云服务中，仍须像思必驰 Dream-GSR native162m 一样向原生轻量架构蒸馏或裁剪。"),
        ("2", "整句双向与 10 秒窗长的非流式约束",
         "模型训练最长窗口为 10 s，且依赖整句双向掩码注意力与 8 步 CFM 采样，天然适配离线精修、会议纪要与异步质检，难以直接用于 <100 ms 超低时延实时通话降噪。"),
        ("3", "离散码本重合成的极值保真天花板",
         "在 URGENT 2026 系统级对比中，TIMUSE 的 CAcc (80.61%) 与 SpkSim (0.640) 已领跑离散模型，但距离连续域最强 UniPASE (86.85% / 0.720) 仍有一定离散量化差距，直接喂入高精度 ASR 需谨慎评估。"),
    ]
    for i, (num, t, d) in enumerate(lims):
        ly = 1.76 + i * 1.48
        add_rect(slide, lx + 0.18, ly, lw - 0.36, 1.32, fill=C_WHITE, border=C_BORDER, border_pt=0.75)
        add_badge(slide, lx + 0.32, ly + 0.18, num, size=0.28, bg=C_RED if i == 2 else C_NAVY, font_size=9.5)
        add_textbox(slide, lx + 0.70, ly + 0.16, lw - 1.02, 0.28, text=t, font_size=9.5, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, lx + 0.70, ly + 0.48, lw - 1.02, 0.72, text=d, font_size=8.0, color=C_TEXT, line_spacing=1.24, margin=(0, 0, 0, 0))

    # Right: 3-phase evolution roadmap
    rx = lx + lw + 0.24
    rw = CONTENT_W - lw - 0.24
    add_rect(slide, rx, 1.18, rw, 5.20, fill=C_WHITE, border=C_BORDER, border_pt=0.8)
    add_rect(slide, rx, 1.18, rw, 0.38, fill=C_RED, border=None)
    add_textbox(slide, rx + 0.16, 1.18, rw - 0.32, 0.38, text="三阶段应用与研究演进路线图",
                font_size=9.4, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    phases = [
        ("PHASE 1 · 即刻可用", "离线极端受损语音修复与播客/档案焕新", C_NAVY, [
            "针对强噪、远场、低采样率/低码率电话录音与丢包受损音档；",
            "充分发挥 RTX 5090 RTF 0.104 效率，批量输出高感知 24 kHz 语音。",
        ], "核心价值：显著拉升人类主观听感与 NISQA/OVRL"),
        ("PHASE 2 · 工业融合", "轻量化蒸馏 + 与 READ 解耦协同防幻觉", C_RED, [
            "将 7B DLM 能力沉淀至 ~160M 原生音频 DLM（<3.5 GiB 显存）；",
            "在 SNR < 5 dB 下作为 Tri-Token READ 第三参考流形兜底极端噪声。",
        ], "核心价值：避免生成式幻觉，稳步压低真实生产 WER"),
        ("PHASE 3 · 远期前沿", "指令驱动的 DLM 统一语音信号处理基座", C_NAVY, [
            "激活已预留的自然语言指令接口 u，在同一框架内融合：",
            "通用增强 · 语音分离 · 目标说话人提取 · 语音编辑与修复。",
        ], "核心价值：迈向单模型通用音频多任务智能体"),
    ]
    for i, (tag, ptitle, acc_c, bullets, kpi) in enumerate(phases):
        py = 1.76 + i * 1.48
        add_rect(slide, rx + 0.18, py, rw - 0.36, 1.32, fill=C_RED_PALE if i == 1 else C_BG_LIGHT,
                 border=C_RED_MID if i == 1 else C_BORDER, border_pt=0.8)
        add_rect(slide, rx + 0.18, py, 0.06, 1.32, fill=acc_c, border=None)
        add_pill(slide, rx + 0.34, py + 0.13, 1.48, 0.22, tag, fg=C_WHITE, bg=acc_c, border=acc_c, font_size=6.8)
        add_textbox(slide, rx + 1.92, py + 0.11, rw - 2.22, 0.26, text=ptitle, font_size=9.3, bold=True,
                    color=C_BLACK, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        tb = add_textbox(slide, rx + 0.34, py + 0.43, rw - 0.66, 0.56, margin=(0, 0, 0, 0))
        for j, b in enumerate(bullets):
            add_rich_para(tb.text_frame, [("▸ ", 7.9, True, acc_c), (b, 7.9, False, C_TEXT)],
                          first=(j == 0), line_spacing=1.22, space_after=3.5)
        add_textbox(slide, rx + 0.34, py + 1.03, rw - 0.66, 0.20, text=kpi, font_size=7.5, bold=True,
                    color=C_RED_DARK if i == 1 else C_NAVY, margin=(0, 0, 0, 0))


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def main() -> None:
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    builders = [
        build_slide_01_cover,
        build_slide_02_agenda,
        build_slide_03_challenge,
        build_slide_04_paradigms,
        build_slide_05_overview,
        build_slide_06_stage1,
        build_slide_07_stage2_data,
        build_slide_08_table1,
        build_slide_09_table2,
        build_slide_10_ablation_fig2,
        build_slide_11_aispeech,
        build_slide_12_roadmap,
    ]
    for fn in builders:
        fn(prs)

    prs.save(str(OUT_PPTX))
    print(f"[OK] Built {OUT_PPTX} ({len(prs.slides)} slides, {OUT_PPTX.stat().st_size//1024} KB)")


if __name__ == "__main__":
    main()
