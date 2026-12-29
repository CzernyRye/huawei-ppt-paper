#!/usr/bin/env python3
"""Build a 12-slide native editable Huawei-style PPTX for SURE-Tagger (arXiv:2610.32198v2)."""

from __future__ import annotations

from pathlib import Path
from typing import Iterable, List, Optional, Sequence, Tuple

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
OUT_PPTX = BASE_DIR / "SURE-Tagger_论文深度洞察.pptx"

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

FONT_CN = "Noto Sans CJK SC"
FONT_MONO = "DejaVu Sans Mono"

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)
MARGIN_X = 0.48
CONTENT_W = 13.333 - 2 * MARGIN_X  # 12.373 in
TOTAL_SLIDES = 12


# ---------------------------------------------------------------------------
# XML / Styling Helpers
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


def set_cell_border(cell, color_hex: str = "D9D9D9", width_pt: float = 0.6,
                    sides: Tuple[str, ...] = ("lnL", "lnR", "lnT", "lnB")) -> None:
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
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


def set_cell_margins(cell, l: float = 0.06, r: float = 0.06, t: float = 0.035, b: float = 0.035) -> None:
    cell.margin_left = Inches(l)
    cell.margin_right = Inches(r)
    cell.margin_top = Inches(t)
    cell.margin_bottom = Inches(b)


def remove_shadow(shape) -> None:
    shape.shadow.inherit = False
    el = shape._element
    # Disable theme default drop shadow (<a:effectRef idx="2"> -> idx="0")
    p_style = el.find(qn("p:style"))
    if p_style is not None:
        eff_ref = p_style.find(qn("a:effectRef"))
        if eff_ref is not None:
            eff_ref.set("idx", "0")
    # Explicitly attach empty <a:effectLst/> to spPr
    spPr = el.find(qn("p:spPr"))
    if spPr is not None:
        for old in spPr.findall(qn("a:effectLst")):
            spPr.remove(old)
        spPr.append(OxmlElement("a:effectLst"))


def add_rect(slide, x: float, y: float, w: float, h: float,
             fill: Optional[RGBColor] = C_WHITE,
             border: Optional[RGBColor] = C_BORDER,
             border_pt: float = 0.75,
             rounded: bool = False):
    stype = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(stype, Inches(x), Inches(y), Inches(w), Inches(h))
    if rounded:
        try:
            sh.adjustments[0] = 0.06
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
                text: str = "", font_size: float = 10.0,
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
                  pad: float = 0.06,
                  frame_border: Optional[RGBColor] = C_BORDER,
                  frame_fill: Optional[RGBColor] = C_WHITE,
                  caption: Optional[str] = None,
                  caption_h: float = 0.22,
                  caption_size: float = 7.4):
    """Draw a subtle frame and center the image inside while strictly preserving aspect ratio."""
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


def set_notes(slide, notes_text: str) -> None:
    ns = slide.notes_slide
    ns.notes_text_frame.text = notes_text


def add_chapter_nav(slide, active_idx: int) -> None:
    """Top-right segmented chapter navigator: 洞察分析 | 技术解构 | 实证与落地."""
    labels = ["洞察分析", "技术解构", "实证与落地"]
    seg_w = 0.96
    seg_h = 0.30
    total_w = seg_w * 3
    start_x = 13.333 - MARGIN_X - total_w
    y = 0.25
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
                     footer_source: str = "来源：SURE-Tagger (arXiv:2610.32198v2, ICLR 2027) | 上海交通大学 X-LANCE Lab、思必驰 (AISpeech) 等") -> None:
    # White canvas background
    bg = slide.background
    bg.fill.solid()
    bg.fill.fore_color.rgb = C_WHITE

    # Subtle top red hairline (thin, restrained)
    add_rect(slide, 0, 0, 13.333, 0.045, fill=C_RED, border=None)

    # Title area
    title_w = CONTENT_W - (2.98 if chapter_idx is not None else 0.0)
    add_textbox(
        slide, MARGIN_X, 0.21, title_w, 0.42,
        text=title, font_size=15.0, bold=True, color=C_BLACK,
        align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.05,
        margin=(0.0, 0.02, 0.0, 0.0)
    )
    if chapter_idx is not None:
        add_chapter_nav(slide, chapter_idx)

    # Subtitle
    add_textbox(
        slide, MARGIN_X, 0.68, CONTENT_W, 0.28,
        text=subtitle, font_size=9.5, bold=False, color=C_SUB,
        align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.05,
        margin=(0.0, 0.0, 0.0, 0.0)
    )

    # Hairline divider below header
    add_rect(slide, MARGIN_X, 0.99, CONTENT_W, 0.015, fill=C_BORDER, border=None)

    # Bottom viewpoint callout bar
    if viewpoint_label and viewpoint_text:
        vy, vh = 6.60, 0.48
        add_rect(slide, MARGIN_X, vy, CONTENT_W, vh, fill=C_RED_PALE, border=C_RED_MID, border_pt=0.75)
        add_rect(slide, MARGIN_X, vy, 0.065, vh, fill=C_RED, border=None)
        tb = add_textbox(
            slide, MARGIN_X + 0.17, vy, CONTENT_W - 0.26, vh,
            valign=MSO_ANCHOR.MIDDLE, margin=(0.0, 0.02, 0.0, 0.0)
        )
        add_rich_para(
            tb.text_frame,
            [
                (viewpoint_label, 10.0, True, C_RED),
                (viewpoint_text, 9.8, False, C_BLACK),
            ],
            first=True, line_spacing=1.12, space_after=0
        )

    # Subtle footer source & slide number
    add_textbox(
        slide, MARGIN_X, 7.15, CONTENT_W - 1.0, 0.24,
        text=footer_source, font_size=7.3, color=C_MUTED,
        align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0)
    )
    add_textbox(
        slide, 13.333 - MARGIN_X - 0.9, 7.15, 0.9, 0.24,
        text=f"{page_num} / {TOTAL_SLIDES}", font_size=7.8, color=C_MUTED,
        align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0)
    )


def add_red_badge(slide, x: float, y: float, text: str, size: float = 0.25, font_size: float = 9.0):
    sh = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(size), Inches(size))
    sh.fill.solid()
    sh.fill.fore_color.rgb = C_RED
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


def add_arrow_right(slide, x: float, y: float, w: float = 0.22, h: float = 0.16,
                    color: RGBColor = C_RED):
    sh = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid()
    sh.fill.fore_color.rgb = color
    sh.line.fill.background()
    remove_shadow(sh)
    return sh


def add_diamond(slide, x: float, y: float, w: float = 0.22, h: float = 0.22,
                color: RGBColor = C_RED):
    sh = slide.shapes.add_shape(MSO_SHAPE.DIAMOND, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid()
    sh.fill.fore_color.rgb = color
    sh.line.fill.background()
    remove_shadow(sh)
    return sh


# ---------------------------------------------------------------------------
# Slide Builders (1 to 12)
# ---------------------------------------------------------------------------
def build_slide_01_cover(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = slide.background
    bg.fill.solid()
    bg.fill.fore_color.rgb = C_WHITE

    # Restrained top red bar
    add_rect(slide, 0, 0, 13.333, 0.08, fill=C_RED, border=None)

    # Kicker
    add_textbox(
        slide, 0.72, 1.08, 6.2, 0.32,
        text="ICLR 2027 · 语音表征与数据工程深度解读",
        font_size=11.0, bold=True, color=C_RED, margin=(0, 0, 0, 0)
    )

    # Main Title
    tb = add_textbox(slide, 0.72, 1.50, 6.65, 2.00, margin=(0, 0, 0, 0))
    add_rich_para(
        tb.text_frame,
        [("SURE-Tagger 论文深度洞察", 32.0, True, C_BLACK)],
        first=True, line_spacing=1.12, space_after=8
    )
    add_rich_para(
        tb.text_frame,
        [("用半结构化语音表征打通\n“标注—评测—选数”闭环", 24.5, True, C_BLACK)],
        line_spacing=1.22, space_after=0
    )

    # Thin Huawei-red accent rule
    add_rect(slide, 0.72, 3.62, 1.65, 0.055, fill=C_RED, border=None)

    # Paper English subtitle
    add_textbox(
        slide, 0.72, 3.84, 6.55, 0.68,
        text="Structured Speech Representations for Compositional Evaluation\nand Targeted Data Selection  (arXiv:2610.32198v2)",
        font_size=11.8, color=C_SUB, line_spacing=1.32, margin=(0, 0, 0, 0)
    )

    # 3 compact thin-outline topic cards
    cards = [
        ("半结构化 5 层表征", "19 结构轴 + 10 描述轴 + 显式 null"),
        ("跨库组合式诊断", "10 库聚类误差解释力 15.8× 提升"),
        ("1 小时定向选数", "Qwen3-ASR 综合误差相对降 14.3%"),
    ]
    cw, ch, gap = 2.08, 0.90, 0.16
    cy = 4.92
    for i, (ct, cd) in enumerate(cards):
        cx = 0.72 + i * (cw + gap)
        add_rect(slide, cx, cy, cw, ch, fill=C_BG_LIGHT, border=C_BORDER_STRONG, border_pt=0.75)
        add_rect(slide, cx, cy, cw, 0.04, fill=C_RED if i == 2 else C_NAVY, border=None)
        add_textbox(slide, cx + 0.13, cy + 0.16, cw - 0.24, 0.28,
                    text=ct, font_size=10.8, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, cx + 0.13, cy + 0.46, cw - 0.24, 0.36,
                    text=cd, font_size=8.6, color=C_SUB, line_spacing=1.18, margin=(0, 0, 0, 0))

    # Right clean generated editorial visual (strictly text-free)
    add_image_fit(
        slide, FIG_DIR / "gen_cover_visual.png",
        x=7.52, y=1.32, w=5.25, h=4.55, pad=0.05,
        frame_border=None, frame_fill=C_WHITE
    )

    # Bottom hairline & metadata
    add_rect(slide, 0.72, 6.45, 11.89, 0.015, fill=C_BORDER, border=None)
    add_textbox(
        slide, 0.72, 6.60, 10.0, 0.36,
        text="论文团队：Jing Peng, Huifei Wang, Weihan Chen, ..., Kai Yu（上海交通大学 X-LANCE Lab、思必驰 AISpeech 等）  |  整理日期：2026年12月29日",
        font_size=9.2, color=C_SUB, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0)
    )
    add_textbox(
        slide, 11.2, 6.60, 1.4, 0.36,
        text="汇报版 · 12 页", font_size=9.0, color=C_MUTED,
        align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0)
    )

    set_notes(slide, (
        "【开场演讲稿】各位好，今天我们深入拆解来自上海交通大学 X-LANCE Lab 与思必驰（AISpeech）等团队的 ICLR 2027 论文《SURE-Tagger》（arXiv:2610.32198v2）。\n"
        "这篇论文直击当前语音大模型研发中的一个核心痛点：我们有越来越多自由文本的 Speech Captioning 模型，但它们的输出既不能稳定对比、也不能精确切片查错，更无法直接指导微调数据筛选。\n"
        "SURE-Tagger 提出了一套“半结构化五层语音表征 + 显式 null 拒答 + 轻量专家采证 + LLM 融合裁决”的工程范式，在 1 小时极小微调预算下让 Qwen3-ASR-1.7B 错误率相对下降 14.3%，而随机与 Caption 选数反而让模型变差。\n"
        "整份报告按华为技术洞察经典三段式展开：洞察分析、技术解构、实证与落地，共 12 页。"
    ))


def build_slide_02_agenda(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="从“不可比的自由描述”到“可计算的语音资产”：全篇三段式技术洞察主线",
        subtitle="围绕 Why（为何传统方案失效）→ What（如何构建表征与评测基准）→ How（实证收益、边界批判与落地路径）层层递进",
        page_num=2,
        chapter_idx=None,
    )

    parts = [
        (
            "01", "洞察分析", "P3 – P4", C_NAVY,
            "为什么自由文本与整库均分不够用？",
            [
                ("P3 现实挑战", "剖析省略歧义（未提≠没有）、聚合失真、1h盲采退化三大结构性矛盾"),
                ("P4 技术谱系", "横向对比 Omni-Captioner、Omni-Flash、Vox-Profile、SURE 与本文路线"),
            ],
            "核心输出：确立“显式三态 + 感知推理解耦”的必然性"
        ),
        (
            "02", "技术解构", "P5 – P7", C_RED,
            "SURE-Tagger 与 Tag-Bench 如何设计？",
            [
                ("P5 五层 Schema", "形式化 S*(x) 与三态语义，厘清 [] 确认否定与 null 证据不足"),
                ("P6 证据融合管线", "3.91B 轻量专家条件路由 + >90% 语种冲突校验 + 单次 LLM 裁决"),
                ("P7 Tag-Bench", "650 真实录音 + 500 智能体可控合成（396 组合因子空间）与三档计分"),
            ],
            "核心输出：掌握可复现、可审计的架构与评测协议"
        ),
        (
            "03", "实证与落地", "P8 – P12", C_NAVY,
            "真实收益有多大？如何迁入企业飞轮？",
            [
                ("P8 标注质量", "25/29 与 24/29 维度第一、人工盲评 79.5%、重合成偏好 59.1%"),
                ("P9 组合式诊断", "10 库 6 簇热力图定位崩溃场景，η²=0.348（Caption 仅 0.022）"),
                ("P10 定向选数", "1h 预算 Qwen3-ASR 降 14.3% vs 随机 +12.3%；Whisper 跨模型验证"),
                ("P11–P12 批判落地", "null-as-zero 反套利、三大工程边界及 AISpeech 实战路线图"),
            ],
            "核心输出：形成“诊断—选数—合成—迭代”落地蓝图"
        ),
    ]

    pw, gap = 3.96, 0.245
    py, ph = 1.32, 3.30
    for i, (num, title, prange, accent, q, items, foot) in enumerate(parts):
        px = MARGIN_X + i * (pw + gap)
        add_rect(slide, px, py, pw, ph, fill=C_WHITE, border=C_BORDER_STRONG, border_pt=0.8)
        add_rect(slide, px, py, pw, 0.06, fill=accent, border=None)

        # Header band
        add_textbox(slide, px + 0.20, py + 0.16, 0.65, 0.42,
                    text=num, font_size=22, bold=True, color=accent, margin=(0, 0, 0, 0))
        add_textbox(slide, px + 0.78, py + 0.18, 2.0, 0.36,
                    text=title, font_size=15.0, bold=True, color=C_BLACK,
                    valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        pill = add_rect(slide, px + pw - 0.96, py + 0.23, 0.78, 0.26,
                        fill=C_RED_PALE if accent == C_RED else C_NAVY_PALE,
                        border=C_RED_MID if accent == C_RED else C_NAVY_BORDER, border_pt=0.6)
        tfp = pill.text_frame
        tfp.vertical_anchor = MSO_ANCHOR.MIDDLE
        tfp.margin_left = tfp.margin_right = tfp.margin_top = tfp.margin_bottom = Inches(0)
        p = tfp.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = prange
        r.font.size = Pt(8.5)
        r.font.bold = True
        r.font.color.rgb = accent
        set_east_asian_font(r)

        # Guiding question
        add_textbox(slide, px + 0.20, py + 0.62, pw - 0.40, 0.32,
                    text=q, font_size=10.2, bold=True, color=C_SUB, margin=(0, 0, 0, 0))
        add_rect(slide, px + 0.20, py + 0.96, pw - 0.40, 0.012, fill=C_BORDER, border=None)

        # Bullets
        tb = add_textbox(slide, px + 0.20, py + 1.07, pw - 0.38, 1.72, margin=(0, 0, 0, 0))
        for j, (k, v) in enumerate(items):
            add_rich_para(
                tb.text_frame,
                [("▪ ", 9.5, True, accent), (f"{k}：", 9.6, True, C_BLACK), (v, 9.2, False, C_TEXT)],
                first=(j == 0), line_spacing=1.22, space_after=5.0
            )

        # Bottom summary strip inside column
        add_rect(slide, px + 0.14, py + ph - 0.46, pw - 0.28, 0.33,
                 fill=C_BG_GRAY, border=None)
        add_textbox(slide, px + 0.22, py + ph - 0.46, pw - 0.42, 0.33,
                    text=foot, font_size=8.3, bold=True, color=accent,
                    valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    # Bottom Native Closed-Loop Flow Diagram
    add_textbox(slide, MARGIN_X, 4.92, CONTENT_W, 0.28,
                text="核心技术主线：一条打通“原始音频 → 结构化资产 → 靶向提效”的六步闭环",
                font_size=11.0, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))

    steps = [
        ("1", "多源原始音频", "10 库异构语音\n英/中/泰多场景", C_BG_GRAY, C_BORDER_STRONG),
        ("2", "轻量专家采证", "LID→Diarize/AED\n激活 1.95–3.11B", C_NAVY_PALE, C_NAVY_BORDER),
        ("3", "LLM 融合与拒答", "冲突校验 + 单次推理\n显式 null 留痕", C_NAVY_PALE, C_NAVY_BORDER),
        ("4", "跨库组合式诊断", "k-medoids 6 簇\n合取谓词切片", C_RED_PALE, C_RED_MID),
        ("5", "误差加权选数", "w=(r+1e-3)² 采样\n独立池 3600s", C_RED_PALE, C_RED_MID),
        ("6", "1h 靶向微调", "Qwen3-ASR −14.3%\n反哺模型迭代", C_WHITE, C_RED),
    ]
    bw, bh, agap = 1.82, 1.05, 0.29
    by = 5.30
    for i, (idx, st, sd, bfill, bborder) in enumerate(steps):
        bx = MARGIN_X + i * (bw + agap)
        is_last = (i == 5)
        add_rect(slide, bx, by, bw, bh, fill=bfill, border=bborder, border_pt=1.3 if is_last else 0.8, rounded=True)
        add_red_badge(slide, bx + 0.12, by + 0.12, idx, size=0.24, font_size=8.5)
        add_textbox(slide, bx + 0.41, by + 0.10, bw - 0.50, 0.28,
                    text=st, font_size=9.7, bold=True, color=C_RED if is_last else C_BLACK,
                    valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_textbox(slide, bx + 0.12, by + 0.45, bw - 0.24, 0.50,
                    text=sd, font_size=8.4, color=C_SUB, line_spacing=1.22,
                    valign=MSO_ANCHOR.TOP, margin=(0, 0, 0, 0))
        if i < 5:
            add_arrow_right(slide, bx + bw + 0.045, by + bh / 2 - 0.08, w=0.20, h=0.16,
                            color=C_RED if i >= 2 else C_NAVY)

    # Feedback return line (Step 6 -> Step 4/5)
    add_rect(slide, MARGIN_X + 3 * (bw + agap) + bw / 2, by + bh + 0.12,
             2 * (bw + agap), 0.025, fill=C_RED, border=None)
    add_rect(slide, MARGIN_X + 3 * (bw + agap) + bw / 2, by + bh + 0.01,
             0.025, 0.13, fill=C_RED, border=None)
    add_rect(slide, MARGIN_X + 5 * (bw + agap) + bw / 2, by + bh + 0.01,
             0.025, 0.13, fill=C_RED, border=None)
    fb_lbl = add_textbox(
        slide, MARGIN_X + 3 * (bw + agap) + bw / 2 + 0.55, by + bh + 0.16, 3.1, 0.24,
        text="◀  更新模型误差画像，驱动下一轮诊断与选数飞轮",
        font_size=8.2, bold=True, color=C_RED, align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0)
    )

    set_notes(slide, (
        "【目录导览】这一页展示全篇汇报的三段式逻辑。\n"
        "第一部分“洞察分析”（P3–P4）：揭示现有语音自由描述和整库均分的三大盲区，并把 SURE-Tagger 放进整个领域的技术谱系里定位。\n"
        "第二部分“技术解构”（P5–P7）：拆解五层半结构化 Schema 的数学定义、3.91B 轻量专家条件路由与 LLM 证据融合，以及 Tag-Bench 的智能体可控合成与防套利计分机制。\n"
        "第三部分“实证与落地”（P8–P12）：用完整实验数据检验标注质量、跨库诊断力与 1 小时定向选数收益，最后批判性剖析局限并给出企业级数据飞轮路线图。\n"
        "底部这张六步流程图，就是整篇论文的核心主线：从原始音频出发，产出的不是给人类随手浏览的一段英文描述，而是可计算、可聚类、可加权采样的结构化语音资产。"
    ))


def build_slide_03_challenges(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="现有语音标注与评测难以支撑定向优化，难点在于描述歧义、聚合失真与选数盲目",
        subtitle="现实挑战：当语音大模型进入多场景精细化迭代阶段，自由文本 Caption 与整库均分成为精准提效的主要瓶颈",
        page_num=3,
        chapter_idx=0,
        viewpoint_label="核心判断：",
        viewpoint_text="“没提到 ≠ 不存在”的语义歧义与“整库均分掩盖长尾崩溃”的评测失真，共同导致小预算数据迭代盲目低效，必须重构显式可计算的底层表征。",
    )

    # Left ~58%: Original Fig 1 + 3 quantified evidence cards
    lx, ly, lw = MARGIN_X, 1.18, 7.12
    add_textbox(slide, lx, ly, lw, 0.25,
                text="成因证据｜自由文本 Caption 歧义 vs 半结构化 Schema 对比（论文原图 Figure 1）",
                font_size=10.0, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    add_image_fit(
        slide, FIG_DIR / "fig1_motivation.png",
        x=lx, y=ly + 0.28, w=lw, h=3.68, pad=0.06,
        frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="出处：arXiv:2610.32198v2 Fig.1；左：自由描述遗漏关键声学属性且难以横向评分；右：显式字段配合 null 标识证据不足。"
    )

    # 3 quantified evidence strip below Fig 1
    ev_cards = [
        ("78.3%", "Captioner 显式拒答率", "表12（650 真实录音 29 轴均值）\nL3 时序层高达 95.3%，难作属性索引", C_NAVY),
        ("5.1% → 86.4%", "Qwen3-ASR 跨簇误差跨度", "表2（长纯净 C03 vs 极短稀疏 C04）\n整库均分 5.50% 完全掩盖极端退化", C_RED),
        ("+12.3%", "1h 随机选数微调反退化", "表3a（Qwen3-ASR-1.7B, 3种子均值）\n盲目微调比未微调 5.50% 恶化至 6.17%", C_RED),
    ]
    ew, eh, egap = (lw - 0.30) / 3, 1.16, 0.15
    ey = ly + 4.10
    for i, (num, etitle, edesc, col) in enumerate(ev_cards):
        ex = lx + i * (ew + egap)
        add_rect(slide, ex, ey, ew, eh, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.75)
        add_rect(slide, ex, ey, 0.05, eh, fill=col, border=None)
        add_textbox(slide, ex + 0.13, ey + 0.10, ew - 0.20, 0.36,
                    text=num, font_size=17.5, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, ex + 0.13, ey + 0.45, ew - 0.20, 0.24,
                    text=etitle, font_size=9.2, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, ex + 0.13, ey + 0.69, ew - 0.20, 0.42,
                    text=edesc, font_size=7.9, color=C_SUB, line_spacing=1.18, margin=(0, 0, 0, 0))

    # Right ~38%: 3 stacked challenge cards (huawei-challenge-ppt style)
    rx, rw = lx + lw + 0.30, CONTENT_W - lw - 0.30  # 4.953 in
    challenges = [
        (
            "挑战一：自由描述的“省略歧义”",
            [
                ("显式语义缺失", "如何区分“确认无背景音乐/混响”与“模型漏检或证据不足”，消除假阴性污染？"),
                ("跨样本不可比", "如何统一覆盖范围与评分口径，让不同数据集的语音属性可被自动脚本联合检索？"),
            ],
        ),
        (
            "挑战二：整库聚合分的“短板盲区”",
            [
                ("多条件共现解耦", "如何打破数据集边界，按“短时长+低SNR+重叠”等多维组合条件精准切片评测？"),
                ("误差归因与排序", "如何用音频侧属性聚类稳定解释不同 ASR 模型的真实错误方差（而非随机噪声）？"),
            ],
        ),
        (
            "挑战三：小预算微调的“负向漂移”",
            [
                ("靶向样本筛选", "如何在 1 小时等极小预算下，将诊断出的薄弱条件映射为无泄漏候选池的采样权重？"),
                ("防分布偏移退化", "如何避免强基座在小数据 SFT 后因盲采/Caption 误导而出现 WER 反向飙升？"),
            ],
        ),
    ]
    cy = 1.24
    ch = 1.54
    cgap = 0.22
    for i, (chead, bullets) in enumerate(challenges):
        top = cy + i * (ch + cgap)
        add_rect(slide, rx, top, rw, ch, fill=C_WHITE, border=C_BORDER_STRONG, border_pt=0.8)
        # Centered red header pill sitting on top border
        hw = 2.86
        hx = rx + (rw - hw) / 2
        hsh = add_rect(slide, hx, top - 0.14, hw, 0.29, fill=C_WHITE, border=C_RED, border_pt=0.9)
        tfh = hsh.text_frame
        tfh.vertical_anchor = MSO_ANCHOR.MIDDLE
        tfh.margin_left = tfh.margin_right = tfh.margin_top = tfh.margin_bottom = Inches(0)
        p = tfh.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = chead
        r.font.size = Pt(9.8)
        r.font.bold = True
        r.font.color.rgb = C_RED
        set_east_asian_font(r)

        tb = add_textbox(slide, rx + 0.18, top + 0.24, rw - 0.34, ch - 0.32, margin=(0, 0, 0, 0))
        for j, (bk, bv) in enumerate(bullets):
            add_rich_para(
                tb.text_frame,
                [("• ", 9.5, True, C_RED), (f"{bk}：", 9.3, True, C_BLACK), (bv, 9.1, False, C_TEXT)],
                first=(j == 0), line_spacing=1.24, space_after=6.5
            )

    set_notes(slide, (
        "【现实挑战页】这一页严格采用华为技术挑战页“左证据、右问题”的对齐结构。\n"
        "左侧直接引用论文 Figure 1 原图：面对一段“两人室内英语对话伴随笑声”的音频，自由文本 Caption 没提背景音乐也没提混响——问题是“没提到”到底代表不存在，还是模型没听出来？\n"
        "下面三条量化证据说明这不是小瑕疵，而是真金白银的工程损失：第一，Captioner 转结构化时显式拒答率高达 78.3%（L3 时序层甚至 95.3% 空白）；第二，Qwen3-ASR 在整体只有 5.50% 的情况下，遇到极短语音稀疏簇会暴涨到 86.36%；第三，如果直接随机采 1 小时微调，错误率不降反升 +12.3%。\n"
        "右侧一一对应提炼出三个待解的核心技术问题：消除省略歧义、打破整库盲区、以及防小预算选数漂移。"
    ))


def build_slide_04_landscape(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="SURE-Tagger 补齐“富标注—可查询—可驱动选数”断层，走出第三条技术路线",
        subtitle="技术谱系对比：将 SURE-Tagger 与自由描述模型、通用多模态模型、静态元数据及评测基准横向对齐",
        page_num=4,
        chapter_idx=0,
        viewpoint_label="核心判断：",
        viewpoint_text="核心差异不在堆叠更大端到端参数，而在用“轻量专家采证 + LLM 推理裁决”构建三态显式语义契约，第一次把富语音标注转化为可驱动微调的数据资产。",
    )

    headers = ["方法 / 代表工作", "表征形态", "显式拒答 (null)", "跨库组合查询", "感知-推理解耦", "下游选数闭环", "核心定位与局限"]
    rows = [
        ["Omni-Captioner /\nQwen-Omni-Captioner", "自由自然语言\n音频描述", "无原生拒答\n(转写时 78.3% 空)", "弱（依赖文本抽取，\n漏检混淆假阴性）", "否（30B-A3B\n端到端生成）", "差（聚类 η²\n仅 0.022）", "描述丰富但覆盖不一，难以作为稳定样本级记录"],
        ["Qwen3-Omni-Flash\n(通用多模态)", "端到端音频理解\n直接抽取字段", "部分支持\n(拒答率 29.8%)", "中（时序/说话人\n数值精度偏低）", "否（黑盒单模型\n直出结果）", "未验证\n(缺少条件诊断)", "通用强但声学/交互细粒度计数与对齐精度受限"],
        ["Vox-Profile /\nAudioCards", "预定义静态\n元数据标签", "依赖源标签或\n固定分类器", "中（受限于各自\n窄域字段集）", "部分（单一维度\n专用预测器）", "仅做误差分析\n未闭环选数", "分别偏重说话人画像或声效设计，缺少联合语义层"],
        ["Dynamic-SUPERB /\nSURE (前作)", "标准化任务评测\n与打分框架", "聚焦评测协议\n非样本级打标", "任务级评测\n非样本合取切片", "不适用（面向\n模型能力打分）", "无（停留在\n离线榜单阶段）", "解决“怎么公平测”，但未解决样本条件标签缺失"],
        ["SURE-Tagger\n(本文 · ICLR 2027)", "5层显式属性 +\n开放补充描述", "原生三态支持\n(仅 5.6% 拒答)", "强（支持合取谓词\n跨10库精准切片）", "是（3.91B专家 +\n单次LLM裁决）", "强（1h 降错\n14.3% 闭环）", "兼顾高精度结构化与长尾描述，直连评测与训练"],
    ]

    col_widths = [1.95, 1.50, 1.45, 1.75, 1.55, 1.45, 2.723]
    tx, ty = MARGIN_X, 1.24
    row_heights = [0.46, 0.72, 0.72, 0.72, 0.72, 0.78]
    table_shape = slide.shapes.add_table(len(rows) + 1, len(headers), Inches(tx), Inches(ty),
                                         Inches(CONTENT_W), Inches(sum(row_heights)))
    tbl = table_shape.table
    for ci, cw in enumerate(col_widths):
        tbl.columns[ci].width = Inches(cw)
    for ri, rh in enumerate(row_heights):
        tbl.rows[ri].height = Inches(rh)

    # Header row
    for ci, htext in enumerate(headers):
        cell = tbl.cell(0, ci)
        cell.fill.solid()
        cell.fill.fore_color.rgb = C_NAVY
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_cell_margins(cell, 0.06, 0.06, 0.03, 0.03)
        set_cell_border(cell, "1F3A5F", 0.6)
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = htext
        r.font.size = Pt(9.2)
        r.font.bold = True
        r.font.color.rgb = C_WHITE
        set_east_asian_font(r)

    # Body rows
    for ri, rdata in enumerate(rows, start=1):
        is_sure = (ri == 5)
        bg_col = C_RED_PALE if is_sure else (C_WHITE if ri % 2 == 1 else C_BG_LIGHT)
        for ci, val in enumerate(rdata):
            cell = tbl.cell(ri, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg_col
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            set_cell_margins(cell, 0.07, 0.07, 0.04, 0.04)
            set_cell_border(cell, "C7000B" if is_sure else "D9D9D9", 0.9 if is_sure else 0.6)
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if ci in (0, 6) else PP_ALIGN.CENTER
            p.line_spacing = 1.15
            r = p.add_run()
            r.text = val
            r.font.size = Pt(8.6 if ci == 6 else 8.7)
            r.font.bold = is_sure and ci in (0, 2, 3, 4, 5)
            if is_sure and ci in (0, 2, 3, 4, 5):
                r.font.color.rgb = C_RED_DARK
            elif ci == 0:
                r.font.bold = True
                r.font.color.rgb = C_BLACK
            else:
                r.font.color.rgb = C_TEXT
            set_east_asian_font(r)

    # Bottom 3 insight cards explaining the paradigm shift
    shifts = [
        ("范式跃迁一", "自由文本 → 显式三态契约", "保留自然语言开放描述的同时，用预定义值域 + null 显式区分“确认不存在”与“证据不足”，让每条语音变成可 SQL/布尔查询的记录。", C_NAVY),
        ("范式跃迁二", "巨型黑盒 → 专家感知与推理解耦", "舍弃 30B+ 端到端硬猜时序/人数，让 1.95–3.11B 轻量专业模型采证，再交由单次 LLM 依据约束交叉核验与冲突裁决。", C_RED),
        ("范式跃迁三", "静态打分 → 诊断驱动的数据飞轮", "打破“评测归评测、训练归训练”孤岛，把同一套 Schema 既用于跨库条件切片诊断，也用于无泄漏候选池的靶向加权采样。", C_NAVY),
    ]
    sw, sh, sgap = (CONTENT_W - 0.36) / 3, 1.00, 0.18
    sy = 5.48
    for i, (tag, stitle, sbody, col) in enumerate(shifts):
        sx = MARGIN_X + i * (sw + sgap)
        add_rect(slide, sx, sy, sw, sh, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.75)
        add_rect(slide, sx, sy, sw, 0.04, fill=col, border=None)
        add_textbox(slide, sx + 0.14, sy + 0.10, 0.92, 0.22,
                    text=tag, font_size=8.0, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, sx + 1.00, sy + 0.08, sw - 1.12, 0.24,
                    text=stitle, font_size=9.5, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, sx + 0.14, sy + 0.36, sw - 0.28, 0.56,
                    text=sbody, font_size=8.2, color=C_SUB, line_spacing=1.22, margin=(0, 0, 0, 0))

    set_notes(slide, (
        "【技术谱系对比】为什么说 SURE-Tagger 走出了第三条路线？\n"
        "过去业界主要有两大方向：一类以 Qwen-Omni-Captioner 和 Qwen3-Omni-Flash 为代表，走端到端多模态直出路线，自由描述很生动，但结构化时序计数、多人重叠容易漏检或大量吐出 null；另一类以 Vox-Profile、AudioCards 或 Dynamic-SUPERB/SURE 为代表，要么字段窄（只管说话人或音效），要么停留在离线评测框架，没有样本级条件标签去反哺训练。\n"
        "SURE-Tagger 的巧妙在于做了一层“架构解耦”：信号级任务交给专业小模型，语义级融合与拒答交给 LLM，既拿到了 19 个精确可查的结构轴，又保住了 10 个开放描述轴，最终实现评测—选数—微调闭环。"
    ))


def build_slide_05_schema(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="技术一：五层半结构化 Schema 兼顾“精确可查询”与“语义完整性”，以显式 null 根除幻觉",
        subtitle="表征形式化设计：将语音解构为 19 个可计算结构轴 + 10 个开放描述轴，建立严谨的三态语义与合取查询语法",
        page_num=5,
        chapter_idx=1,
        viewpoint_label="技术启示：",
        viewpoint_text="区分 []（确认不存在）与 null（证据不足），是跨数据集组合查询不引入假阴性噪声、实现严谨模型归因的数学前提。",
    )

    # Left 54%: Native 6-band layered schema diagram + formula box
    lx, lw = MARGIN_X, 6.72
    add_textbox(slide, lx, 1.15, lw, 0.26,
                text="五层半结构化语义架构 + 开放描述层（Tag-Bench 共 29 个评分轴）",
                font_size=10.2, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))

    layers = [
        ("L1  词汇内容层", "Lexical Content", "6 轴", "ASR 转写 · 语种 · 词数 · 重复标记/次数 · 填充词比例", C_NAVY_PALE, C_NAVY),
        ("L2  说话人特征层", "Speaker Traits", "5 轴", "说话人数量 · 是否有人声 · 是否多人 · 重叠标记 · 性别序列", C_NAVY_PALE, C_NAVY),
        ("L3  时序交互层", "Temporal Structure", "4 轴", "说话人切换次数 · 切换标记 · 重叠时长占比 · 切换率(/min)", C_RED_PALE, C_RED),
        ("L4  副语言层", "Paralinguistic", "待扩展", "Schema 已预留情绪/口音/韵律接口（benchmark-v1 计 n/a）", C_BG_GRAY, C_MUTED),
        ("L5  声学场景层", "Acoustic & Events", "4 轴", "非语音/静音占比 · 语音/音乐事件集 · 音乐标记 · 外部噪声类型集", C_NAVY_PALE, C_NAVY),
        ("D   开放描述层", "Descriptive Fields", "10/12 轴", "背景 · 声音摘要 · Caption · 清晰度 · 短语 · 主导内容 · 分面 · 假设 · 说话人 · 主题", C_BG_LIGHT, C_SUB),
    ]
    ly0, lh, lgap = 1.48, 0.62, 0.08
    for i, (lname, len_name, badge, fields, fill, accent) in enumerate(layers):
        yy = ly0 + i * (lh + lgap)
        add_rect(slide, lx, yy, lw, lh, fill=fill, border=C_BORDER_STRONG if accent != C_MUTED else C_BORDER, border_pt=0.75)
        add_rect(slide, lx, yy, 0.075, lh, fill=accent, border=None)
        add_textbox(slide, lx + 0.16, yy + 0.06, 1.80, 0.27,
                    text=lname, font_size=9.9, bold=True, color=C_BLACK if accent != C_MUTED else C_SUB, margin=(0, 0, 0, 0))
        add_textbox(slide, lx + 0.16, yy + 0.32, 1.80, 0.22,
                    text=len_name, font_size=7.6, color=C_MUTED, margin=(0, 0, 0, 0))

        # Axis count pill
        bp = add_rect(slide, lx + 1.98, yy + 0.18, 0.72, 0.25, fill=C_WHITE, border=accent, border_pt=0.75, rounded=True)
        btf = bp.text_frame
        btf.vertical_anchor = MSO_ANCHOR.MIDDLE
        btf.margin_left = btf.margin_right = btf.margin_top = btf.margin_bottom = Inches(0)
        pr = btf.paragraphs[0]
        pr.alignment = PP_ALIGN.CENTER
        rr = pr.add_run()
        rr.text = badge
        rr.font.size = Pt(7.9)
        rr.font.bold = True
        rr.font.color.rgb = accent
        set_east_asian_font(rr)

        add_textbox(slide, lx + 2.83, yy + 0.06, lw - 2.98, lh - 0.12,
                    text=fields, font_size=8.6, color=C_TEXT, valign=MSO_ANCHOR.MIDDLE,
                    line_spacing=1.18, margin=(0, 0, 0, 0))

    # Formula box below layers
    fy = ly0 + 6 * (lh + lgap) + 0.06
    add_rect(slide, lx, fy, lw, 0.76, fill=C_BG_GRAY, border=C_BORDER_STRONG, border_pt=0.75)
    add_textbox(slide, lx + 0.16, fy + 0.06, lw - 0.30, 0.22,
                text="核心数学定义（论文式 1–2）", font_size=8.3, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    add_textbox(slide, lx + 0.16, fy + 0.29, lw - 0.30, 0.38,
                text="S*(x) = ( {(k_i, v_i(x))}_{i=1..K}, d(x) ),   v_i(x) ∈ Γ_i ∪ { null }",
                font_size=10.3, bold=True, color=C_BLACK, font_name=FONT_MONO,
                valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    # Right 42%: 3 numbered mechanisms + mini JSON snippet
    rx, rw = lx + lw + 0.34, CONTENT_W - lw - 0.34  # 5.313 in
    items = [
        (
            "1", "三态语义边界：彻底区分“不存在”与“不知”",
            "• 确认值 (v_i ∈ Γ_i)：有充分声学/文本证据支撑的取值，含显式否定（如 false 或空集合 []）；\n• 证据不足 (v_i = null)：冲突无法消解或观测缺失时强制拒答，绝不猜测填补。"
        ),
        (
            "2", "组合合取查询：支持跨异构库任意条件切片",
            "• 定义谓词集合 q = {(k_i, c_i)}_{i∈I}，仅保留所有显式字段严格满足的样本 P_q = {x | S*(x) ⊨ q}；\n• 示例：speaker_count ≥ 2 ∧ overlap = true ∧ reverb = high ∧ language = English；null 不计入负例。"
        ),
        (
            "3", "结构与描述互补：兼顾程序可计算与长尾细节",
            "• 19 个结构轴用于自动化聚类、统计与指标对比；\n• 10 个开放描述轴 d(x) 留住情感氛围、远场细节、声学假设等预定义枚举难以穷尽的信息。"
        ),
    ]
    iy = 1.24
    ih = 1.05
    igap = 0.12
    for num, head, body in items:
        add_rect(slide, rx, iy, rw, ih, fill=C_WHITE, border=C_BORDER, border_pt=0.75)
        add_red_badge(slide, rx + 0.13, iy + 0.12, num, size=0.23, font_size=8.4)
        add_textbox(slide, rx + 0.43, iy + 0.09, rw - 0.56, 0.28,
                    text=head, font_size=9.7, bold=True, color=C_RED_DARK,
                    valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_textbox(slide, rx + 0.16, iy + 0.39, rw - 0.30, 0.60,
                    text=body, font_size=8.5, color=C_TEXT, line_spacing=1.22, margin=(0, 0, 0, 0))
        iy += ih + igap

    # Mini JSON snippet illustrating [] vs null
    jy = iy + 0.03
    jh = 1.72
    add_rect(slide, rx, jy, rw, jh, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.8)
    add_rect(slide, rx, jy, rw, 0.27, fill=C_NAVY, border=None)
    add_textbox(slide, rx + 0.14, jy, rw - 0.28, 0.27,
                text="Schema 实例化语义示意（关键字段对比）", font_size=8.4, bold=True, color=C_WHITE,
                valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    json_lines = [
        ("{\n", C_TEXT, False),
        ('  "language": "English",  "speaker_count": 2,\n', C_TEXT, False),
        ('  "overlapping_speech": true,  "overlap_ratio": 0.15,\n', C_TEXT, False),
        ('  "external_noise_type": [],        ', C_NAVY, True),
        ('// 确认无噪声\n', C_MUTED, False),
        ('  "background_music": null,         ', C_RED, True),
        ('// 证据不足拒答\n', C_RED, False),
        ('  "caption": "Casual indoor talk with laughter."\n', C_TEXT, False),
        ("}", C_TEXT, False),
    ]
    tbj = add_textbox(slide, rx + 0.14, jy + 0.33, rw - 0.26, jh - 0.38, margin=(0, 0, 0, 0))
    p = tbj.text_frame.paragraphs[0]
    p.line_spacing = 1.24
    for seg, col, bld in json_lines:
        r = p.add_run()
        r.text = seg
        r.font.size = Pt(8.5)
        r.font.bold = bld
        r.font.color.rgb = col
        set_east_asian_font(r, FONT_MONO)

    set_notes(slide, (
        "【核心技术一：五层 Schema】这一页把 SURE-Tagger 最核心的“数据契约”讲清楚。\n"
        "左侧是五层语义结构加上开放描述层：L1 词汇内容（6轴）、L2 说话人特征（5轴）、L3 时序交互（4轴）、L4 副语言（预留接口，当前 v1 未计分）、L5 声学场景（4轴），以及 D 开放描述层（10个打分轴）。合起来正好是论文反复提到的 29 个评测维度（19 个结构轴 + 10 个描述轴）。\n"
        "右侧要特别强调 JSON 里的这一行对比：`external_noise_type: []` 代表系统有充分证据确认“没有任何外部噪声”，而 `background_music: null` 代表证据不足、明确拒答。在后续组合查询 P_q 中，null 既不满足 true 也不满足 false，这从根本上杜绝了把“漏检”误当成“负样本”的污染。"
    ))


def build_slide_06_pipeline(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="技术二：仅用 1.95–3.11B 轻量专家采证 + 单次 LLM 推理裁决，实现高精度与低幻觉兼得",
        subtitle="证据驱动构建架构：将信号级感知与语义级裁决彻底解耦，所有原始证据保留可追溯日志",
        page_num=6,
        chapter_idx=1,
        viewpoint_label="技术启示：",
        viewpoint_text="“专家模型采信号证据 + LLM 单次逻辑裁决”避免了端到端大模型硬猜声学细节的短板，是兼具工程可控性、可审计性与高精度的最优折中。",
    )

    # Left 59%: Original Figure 2
    lx, lw = MARGIN_X, 7.35
    add_textbox(slide, lx, 1.16, lw, 0.25,
                text="系统架构总览｜多源专家观测 → 证据融合裁决 → 跨库组合评测（论文原图 Figure 2）",
                font_size=10.0, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    add_image_fit(
        slide, FIG_DIR / "fig2_schema_state.png",
        x=lx, y=1.45, w=lw, h=4.22, pad=0.06,
        frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="出处：arXiv:2610.32198v2 Fig.2；(a) 专业感知模型采集证据，(b) 单次 LLM 依据约束输出 S* 并保留溯源，(c) 跨库合取查询诊断。"
    )

    # Bottom parameter metrics strip under Fig 2
    stats = [
        ("3.91B", "全链路唯一总参数量", C_NAVY),
        ("1.95–3.11B", "单条录音动态激活参数", C_RED),
        ("1 次调用", "DeepSeek-V4-Pro 融合", C_NAVY),
        ("+9.72 pt", "LLM 融合语种轴增益", C_RED),
    ]
    sw, sh, sgap = (lw - 0.30) / 4, 0.72, 0.10
    sy = 5.74
    for i, (num, lab, col) in enumerate(stats):
        sx = lx + i * (sw + sgap)
        add_rect(slide, sx, sy, sw, sh, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.75)
        add_textbox(slide, sx, sy + 0.08, sw, 0.33,
                    text=num, font_size=13.5, bold=True, color=col,
                    align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_textbox(slide, sx, sy + 0.42, sw, 0.24,
                    text=lab, font_size=7.9, color=C_SUB,
                    align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    # Right 37%: 3 numbered engineering blocks
    rx, rw = lx + lw + 0.30, CONTENT_W - lw - 0.30  # 4.723 in
    blocks = [
        (
            "1", "条件路由轻量专家矩阵",
            [
                ("动态语种路由", "FireRedLID 先做初判 → 中/英文路由至 MOSS-Diarize，其余语种路由至 DiariZen，避免单一模型水土不服。"),
                ("正交声学取证", "协同 FireRedAED 检测声学事件、ASR 提取转写文本，形成带来源标签的证据集 O(x)。"),
                ("极致轻量化", "相比 30B 级 Captioner，实际执行分支仅 1.95–3.11B，显著降低感知端显存与吞吐压力。"),
            ]
        ),
        (
            "2", ">90% 文本语种冲突裁决",
            [
                ("交叉一致性检查", "在送入 LLM 前，自动比对 LID 初判与 ASR 转写词的语种分布。"),
                ("同组修订 / 跨组置空", "若 >90% 转写词属另一语种：与初判同属一个 diarization 组则修正标签；跨组冲突则强制置 null，杜绝错误级联。"),
                ("全程留痕可审计", "原始观测与校验结果一并保留，供下游人工复核或版本回溯。"),
            ]
        ),
        (
            "3", "单次 LLM 证据融合推理",
            [
                ("约束化合成", "S*(x) = Φ(O(x), c)，由 DeepSeek-V4-Pro 在单次调用中整合字段定义与约束，生成结构值与开放描述。"),
                ("消融实证有效", "在语种轴消融实验中，无 LLM 融合仅 88.90%，引入标准融合提示词后跃升至 98.62%（+9.72 pt）。"),
            ]
        ),
    ]
    by = 1.26
    bheights = [1.80, 1.78, 1.44]
    bgap = 0.14
    for (num, head, items), bh in zip(blocks, bheights):
        add_rect(slide, rx, by, rw, bh, fill=C_WHITE, border=C_BORDER_STRONG, border_pt=0.75)
        add_red_badge(slide, rx + 0.13, by + 0.12, num, size=0.23, font_size=8.4)
        add_textbox(slide, rx + 0.43, by + 0.09, rw - 0.56, 0.28,
                    text=head, font_size=10.0, bold=True, color=C_RED_DARK,
                    valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_rect(slide, rx + 0.13, by + 0.40, rw - 0.26, 0.01, fill=C_BORDER, border=None)
        tb = add_textbox(slide, rx + 0.14, by + 0.46, rw - 0.26, bh - 0.52, margin=(0, 0, 0, 0))
        for j, (bk, bv) in enumerate(items):
            add_rich_para(
                tb.text_frame,
                [("• ", 8.8, True, C_NAVY), (f"{bk}：", 8.7, True, C_BLACK), (bv, 8.4, False, C_TEXT)],
                first=(j == 0), line_spacing=1.20, space_after=4.0
            )
        by += bh + bgap

    set_notes(slide, (
        "【核心技术二：证据驱动构建流水线】这一页看架构。左侧是论文原图 Figure 2，清晰展示三个阶段：(a) 专业感知模型采集局部证据，(b) LLM 依据证据与约束整合出 S*，(c) 在跨库数据集上执行合取查询。\n"
        "最值得关注的工程亮点有两个：第一是“轻”，所有可达分支唯一参数总计仅 3.91B，单条录音只激活 1.95–3.11B；第二是“稳”，在进 LLM 之前先做一条硬规则语种冲突校验（>90% 转写词冲突时，同组修订、跨组置 null），避免 LID 一错错到底。\n"
        "而且消融证明，LLM 不是简单做 JSON 格式搬运工——它把语种轴准确率从 88.90% 拔高到 98.62%，实打实提升了 +9.72 个百分点。"
    ))


def build_slide_07_tagbench(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="评测基座：Tag-Bench 融合 650 真实录音与 500 智能体可控合成场景，攻克组合条件真值缺失",
        subtitle="基准构建方法：既保留真实声学多样性，又用约束验证的智能体合成管线补齐多条件共现的稀缺样本",
        page_num=7,
        chapter_idx=1,
        viewpoint_label="技术启示：",
        viewpoint_text="坚持“冻结脚本 + 渲染日志 + 音频实测”构建真值而非盲信 Prompt 配方，配合 null=1 的三档防胡猜计分，为富语音标注树立了可信标尺。",
    )

    # Top wide banner: Original Figure 3 (very wide aspect ratio 2030x540 ≈ 3.76:1)
    add_textbox(slide, MARGIN_X, 1.14, CONTENT_W, 0.24,
                text="Tag-Bench 智能体可控合成与真实录音融合管线（论文原图 Figure 3）",
                font_size=10.0, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    add_image_fit(
        slide, FIG_DIR / "fig3_tag_bench.png",
        x=MARGIN_X, y=1.40, w=CONTENT_W, h=3.02, pad=0.06,
        frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="出处：arXiv:2610.32198v2 Fig.3；从 Schema 派生因子空间出发，经智能体编排 TTS/VC/混音/声学渲染产出 500 场景，与 650 真实录音汇总为 1,150 条。"
    )

    # Bottom 4 structured cards (clean, balanced horizontal grid)
    cards = [
        (
            "01", "1,150 条双源评测样本", C_NAVY,
            "650 真实录音 + 500 合成场景",
            [
                ("真实语料 (650)", "AMI、FLEURS、LibriSpeech、DESED、FSD50K，覆盖会议/朗读/事件噪声"),
                ("可控合成 (500)", "定向补齐真实语料中稀缺的高重叠、多说话人、强混响组合条件"),
            ]
        ),
        (
            "02", "396 基础组合因子空间", C_RED,
            "11 × 3 × 3 × 2 × 2 = 396 合法组合",
            [
                ("逻辑约束过滤", "11 类合法说话人交互模式（I01–I11，杜绝“多人却无切换无重叠”无效场景）"),
                ("声学与语言扩展", "叠加 3 语速 × 3 SNR × 2 音乐 × 2 混响，并扩至中英码转换及额外 8 语种"),
            ]
        ),
        (
            "03", "反“配方即真值”校准", C_NAVY,
            "严防合成渲染偏差污染 GT",
            [
                ("合成侧真值", "依据冻结脚本、渲染日志与最终渲染音频实测值生成，拒绝照搬输入 Prompt"),
                ("真实侧补全", "保留源库标签，缺失项用 Qwen3.5-Omni-Plus 补全并经人工逐项复核，不确定留 null"),
            ]
        ),
        (
            "04", "29 轴三档防套利计分", C_RED,
            "鼓励诚实拒答、严惩胡编幻觉",
            [
                ("19 结构轴", "有效非 null 得 2·Sim ∈ [0,2]；显式 null 得 1；缺失/非法/报错得 0"),
                ("10 描述轴", "DeepSeek-V4-Pro 连续打分 [0,2]（null=1.0），并用 Grok 4.7 双裁判复验"),
            ]
        ),
    ]
    cw, ch, cgap = (CONTENT_W - 0.36) / 4, 1.94, 0.12
    cy = 4.54
    for i, (num, title, col, sub, bullets) in enumerate(cards):
        cx = MARGIN_X + i * (cw + cgap)
        add_rect(slide, cx, cy, cw, ch, fill=C_WHITE, border=C_BORDER_STRONG, border_pt=0.75)
        add_rect(slide, cx, cy, cw, 0.05, fill=col, border=None)
        add_textbox(slide, cx + 0.13, cy + 0.10, 0.36, 0.28,
                    text=num, font_size=12.0, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, cx + 0.45, cy + 0.10, cw - 0.54, 0.28,
                    text=title, font_size=9.7, bold=True, color=C_BLACK,
                    valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_rect(slide, cx + 0.13, cy + 0.41, cw - 0.26, 0.24, fill=C_RED_PALE if col == C_RED else C_NAVY_PALE, border=None)
        add_textbox(slide, cx + 0.17, cy + 0.41, cw - 0.34, 0.24,
                    text=sub, font_size=7.9, bold=True, color=col,
                    valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

        tb = add_textbox(slide, cx + 0.13, cy + 0.72, cw - 0.24, 1.15, margin=(0, 0, 0, 0))
        for j, (bk, bv) in enumerate(bullets):
            add_rich_para(
                tb.text_frame,
                [("▪ ", 8.5, True, col), (f"{bk}：", 8.3, True, C_BLACK), (bv, 8.1, False, C_TEXT)],
                first=(j == 0), line_spacing=1.20, space_after=4.5
            )

    set_notes(slide, (
        "【评测基座 Tag-Bench】好工具必须有好尺子。因为原图 Figure 3 是超宽长图（2030×540），我们特意把它放在上半区通栏展示，确保每个环节都清晰可读。\n"
        "下半区四张卡片浓缩了 Tag-Bench 最硬核的四个工程设计：\n"
        "1. 双源构成：650 条真实录音 + 500 条合成场景 = 1,150 条；\n"
        "2. 396 基础组合因子空间：先用逻辑约束剔除无效交互，只留 11 类合法模式（比如两人持续重叠、主讲+插话重叠等），再和语速/SNR/音乐/混响做笛卡尔积；\n"
        "3. 反“配方即真值”：这是很多合成 Benchmark 容易翻车的地方——合成音频真正渲染出来后，语速、重叠比和信噪比可能跟输入 Prompt 有偏差，所以必须实测；\n"
        "4. 2/1/0 三档防套利计分：胡猜错给 0 分，诚实说不知道（null）给 1 分，答对给最高 2 分。"
    ))


def build_slide_08_annotation_results(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="实证一：Tag-Bench 29 维拿下 25/29（真实）与 24/29（合成）第一，人工盲评胜率 79.5%",
        subtitle="富语音标注质量评估：所有方法均采用同一 DeepSeek-V4-Pro 完成 Schema 构建，确保感知证据来源的公平对照",
        page_num=8,
        chapter_idx=2,
        viewpoint_label="核心判断：",
        viewpoint_text="无论是自动 29 轴得分、双 LLM 裁判交叉复验、人工层盲评还是标签重合成听测，SURE-Tagger 均对端到端 Caption/Omni 基线形成压倒性优势。",
    )

    # Left 50%: High-DPI cropped Fig 4 radar chart
    lx, lw = MARGIN_X, 6.22
    add_textbox(slide, lx, 1.16, lw, 0.24,
                text="29 轴相对性能得分（RPS）雷达图（论文 PDF P6 原图裁切）",
                font_size=9.8, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    add_image_fit(
        slide, FIG_DIR / "fig4_rps_radar.png",
        x=lx, y=1.43, w=lw, h=4.68, pad=0.06,
        frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="出处：Fig.4；各轴最高分归一化至 1.0；紫色外圈 SURE-Tagger 在多数维度包络基线。"
    )

    # Compact highlight strip under radar
    add_rect(slide, lx, 6.13, lw, 0.36, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.6)
    add_textbox(slide, lx + 0.12, 6.13, lw - 0.24, 0.36,
                text="联合总分 77.28%：领先 Qwen3-Omni-Flash +16.35 pt，领先 Qwen-Omni-Captioner +19.08 pt",
                font_size=8.6, bold=True, color=C_NAVY, align=PP_ALIGN.CENTER,
                valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    # Right 47%: Native Table 1 + 3 compact proof callouts
    rx, rw = lx + lw + 0.28, CONTENT_W - lw - 0.28  # 5.873 in
    add_textbox(slide, rx, 1.16, rw, 0.24,
                text="表 1｜Tag-Bench 绝对得分（%，↑，所有管线共享 DeepSeek-V4-Pro 推理）",
                font_size=9.6, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))

    headers = ["子集 / 方法", "L1", "L2", "L3", "L5", "Struct(19)", "D(10)", "总分(29)"]
    rows = [
        ("Real · Omni-Flash", "79.52", "55.76", "53.86", "55.20", "62.74", "62.89", "62.79", False),
        ("Real · Captioner", "50.29", "54.00", "49.74", "57.64", "52.70", "48.44", "51.23", False),
        ("Real · SURE-Tagger", "84.38", "80.62", "81.84", "81.07", "82.16", "65.09", "76.28", True),
        ("Synth · Omni-Flash", "66.48", "42.29", "50.79", "50.44", "53.44", "55.67", "54.21", False),
        ("Synth · Captioner", "55.41", "75.94", "66.51", "63.15", "64.78", "61.17", "63.54", False),
        ("Synth · SURE-Tagger", "94.46", "79.10", "80.94", "82.20", "84.99", "67.27", "78.88", True),
        ("Comb · Omni-Flash", "72.27", "56.00", "55.86", "58.11", "61.55", "59.74", "60.93", False),
        ("Comb · Captioner", "52.67", "65.71", "59.56", "66.27", "60.41", "53.98", "58.20", False),
        ("Comb · SURE-Tagger", "86.84", "81.01", "81.48", "82.15", "83.19", "66.04", "77.28", True),
    ]
    col_w = [1.65, 0.56, 0.56, 0.56, 0.56, 0.72, 0.58, 0.683]
    rh_list = [0.34] + [0.295] * len(rows)
    tsh = slide.shapes.add_table(len(rows) + 1, len(headers), Inches(rx), Inches(1.43),
                                 Inches(rw), Inches(sum(rh_list)))
    tbl = tsh.table
    for ci, cw in enumerate(col_w):
        tbl.columns[ci].width = Inches(cw)
    for ri, rh in enumerate(rh_list):
        tbl.rows[ri].height = Inches(rh)

    for ci, htext in enumerate(headers):
        cell = tbl.cell(0, ci)
        cell.fill.solid()
        cell.fill.fore_color.rgb = C_NAVY
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_cell_margins(cell, 0.03, 0.03, 0.02, 0.02)
        set_cell_border(cell, "1F3A5F", 0.5)
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
        r = p.add_run()
        r.text = htext
        r.font.size = Pt(7.9)
        r.font.bold = True
        r.font.color.rgb = C_WHITE
        set_east_asian_font(r)

    for ri, row in enumerate(rows, start=1):
        vals, is_sure = row[:-1], row[-1]
        bg_col = C_RED_PALE if is_sure else (C_WHITE if ri % 2 == 1 else C_BG_LIGHT)
        for ci, val in enumerate(vals):
            cell = tbl.cell(ri, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg_col
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            set_cell_margins(cell, 0.035, 0.03, 0.015, 0.015)
            set_cell_border(cell, "C7000B" if is_sure else "D9D9D9", 0.8 if is_sure else 0.5)
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
            r = p.add_run()
            r.text = val
            r.font.size = Pt(7.9)
            r.font.bold = is_sure
            r.font.color.rgb = C_RED_DARK if (is_sure and ci in (0, 5, 7)) else (C_BLACK if is_sure else C_TEXT)
            set_east_asian_font(r)

    # 3 Hard Proof Callouts below Table 1
    proofs = [
        ("79.5%", "人工层盲评胜率（表 10）",
         "200 条独立盲评中 159 次选中 SURE-Tagger；L2 说话人达 95.0%，L3 时序结构达 90.0%，显著超越 Omni-Flash (23) 与 Captioner (1)。", C_RED),
        ("零反转", "跨 LLM 裁判稳健性（表 7）",
         "描述性 10 轴换用 Grok 4.7 重评（不重跑生成）：SURE 66.45% > Omni-Flash 64.90% > Captioner 50.72%，方法排序完全保持一致。", C_NAVY),
        ("59.1%", "标签重合成听测偏好（表 11）",
         "基于标签条件重合成语音的人类偏好：SURE-Tagger 59.1% vs Captioner 27.3%；双人一致偏好 36.4% vs 0.0%，证明标签保留了可还原声学信息。", C_RED),
    ]
    py = 4.54
    ph = 0.60
    pgap = 0.075
    for badge, ptitle, pdesc, col in proofs:
        add_rect(slide, rx, py, rw, ph, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.75)
        add_rect(slide, rx, py, 0.90, ph, fill=C_RED_PALE if col == C_RED else C_NAVY_PALE, border=None)
        add_rect(slide, rx, py, 0.05, ph, fill=col, border=None)
        add_textbox(slide, rx + 0.05, py, 0.85, ph,
                    text=badge, font_size=12.0, bold=True, color=col,
                    align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        tb = add_textbox(slide, rx + 1.00, py + 0.05, rw - 1.12, ph - 0.08,
                         valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_rich_para(
            tb.text_frame,
            [(f"{ptitle}：", 8.6, True, C_BLACK), (pdesc, 7.9, False, C_TEXT)],
            first=True, line_spacing=1.18, space_after=0
        )
        py += ph + pgap

    set_notes(slide, (
        "【实证一：Tag-Bench 标注质量】这一页用雷达图、主表和三重独立旁证交叉锁定结论。\n"
        "左边雷达图可以直观看到，紫色 SURE-Tagger 几乎撑满了全部 29 条轴；在真实语料上拿下 25/29 维度第一，在合成语料上拿下 24/29 第一。\n"
        "右侧表 1 是公平对比——三套系统最后都用同一个 DeepSeek-V4-Pro 生成 Schema，唯一的变量就是前端观测证据质量。SURE-Tagger 结构化 19 轴平均分 83.19%（领先基线超过 21 个百分点），连开放描述 10 轴都反超到 66.04%。\n"
        "下面三张卡片回应审稿人最容易挑剔的三个质疑：第一，人看觉不觉得好？盲评 159/200（79.5%）选它，L2 说话人高达 95%；第二，换裁判会翻转吗？换 Grok 4.7 排序零变化；第三，这些标签真的保留了语音信息吗？条件重合成听测 59.1% vs 27.3%，且双人一致投给 Captioner 的比例是 0%。"
    ))


def build_slide_09_compositional_eval(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="实证二：跨 10 数据集重组 6 大声学条件簇，精准暴露 7 款主流 ASR 模型的隐蔽崩溃场景",
        subtitle="组合式评测（1,000 条样本：英 500 / 中 400 / 泰 100）：仅用 23 个音频侧属性聚类，不含数据源、语种、文本及 ASR 错误",
        page_num=9,
        chapter_idx=2,
        viewpoint_label="核心判断：",
        viewpoint_text="基于 SURE-Tagger 属性聚类的误差方差解释力达 Captioner 的 15.8 倍（η²=0.348 vs 0.022），第一次让模型短板脱离数据集壳子、真正可定位。",
    )

    # Left 46%: Two stacked original paper figures (Fig 5 & Fig 6)
    lx, lw = MARGIN_X, 5.60
    add_textbox(slide, lx, 1.13, lw, 0.22,
                text="① 跨库属性空间重叠（论文原图 Fig.5：MDS 投影）",
                font_size=9.1, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    add_image_fit(
        slide, FIG_DIR / "fig5_mds_space.png",
        x=lx, y=1.37, w=lw, h=2.55, pad=0.04,
        frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="出处：Fig.5；同库内高度分散、跨库间大量重叠，说明按“声学条件”评测远优于按库名。",
        caption_h=0.20, caption_size=7.0
    )

    add_textbox(slide, lx, 3.98, lw, 0.22,
                text="② 单条件与组合条件 WER 热力图（论文原图 Fig.6：500 英文子集）",
                font_size=9.1, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    add_image_fit(
        slide, FIG_DIR / "fig6_hotwer.png",
        x=lx, y=4.22, w=lw, h=2.24, pad=0.04,
        frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="出处：Fig.6；Qwen3-ASR 短音频 WER=47.6%，叠加“高非语音 ≥25%”后暴涨至 83.8%。",
        caption_h=0.20, caption_size=7.0
    )

    # Right 52%: Native color-coded Table 2 Heatmap + η² diagnostic card
    rx, rw = lx + lw + 0.26, CONTENT_W - lw - 0.26  # 6.513 in
    add_textbox(slide, rx, 1.13, rw, 0.22,
                text="表 2｜7 款主流 ASR 模型在 6 大冻结声学条件簇的错误率（%, ↓，微平均）",
                font_size=9.4, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))

    headers = [
        "ASR 模型",
        "C00 (n=341)\n中长干声",
        "C01 (n=122)\n短低 SNR",
        "C02 (n=286)\n短中混响",
        "C03 (n=196)\n长纯净",
        "C04 (n=17)\n极短稀疏",
        "C05 (n=38)\n短噪含音乐",
    ]
    data = [
        ("Parakeet-TDT",          [15.47, 48.06, 14.84, 20.18, 100.00, 100.00]),
        ("Qwen3-ASR-1.7B",        [14.70, 21.53, 12.59,  5.12,  86.36,  17.26]),
        ("MOSS-Transcribe",       [12.50, 36.43, 12.83, 15.03,  85.71,  91.30]),
        ("SenseVoiceSmall",       [10.04, 25.00, 10.00, 13.67,  18.18,  34.78]),
        ("Whisper large-v3 turbo",[17.82, 51.55, 18.35, 17.82, 104.55, 130.43]),
        ("Granite Speech 4.1",    [15.51, 24.81, 16.04, 22.06,  33.33,  73.91]),
        ("FunASR-Flash",          [13.90, 19.85, 13.03, 11.25,  86.36,  13.57]),
    ]

    def heat_color(val: float) -> Tuple[RGBColor, RGBColor, bool]:
        if val >= 80.0:
            return RGBColor(0xC7, 0x00, 0x0B), C_WHITE, True
        if val >= 45.0:
            return RGBColor(0xF4, 0xB8, 0xBB), C_RED_DARK, True
        if val >= 20.0:
            return RGBColor(0xFD, 0xEB, 0xEC), C_BLACK, False
        if val <= 10.5:
            return RGBColor(0xE8, 0xF1, 0xEA), RGBColor(0x1B, 0x5E, 0x20), True
        return C_WHITE, C_TEXT, False

    col_w = [1.85] + [0.777] * 6
    rh_list = [0.46] + [0.39] * len(data)
    tsh = slide.shapes.add_table(len(data) + 1, 7, Inches(rx), Inches(1.38),
                                 Inches(rw), Inches(sum(rh_list)))
    tbl = tsh.table
    for ci, cw in enumerate(col_w):
        tbl.columns[ci].width = Inches(cw)
    for ri, rh in enumerate(rh_list):
        tbl.rows[ri].height = Inches(rh)

    for ci, htext in enumerate(headers):
        cell = tbl.cell(0, ci)
        cell.fill.solid()
        cell.fill.fore_color.rgb = C_NAVY
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_cell_margins(cell, 0.03, 0.03, 0.02, 0.02)
        set_cell_border(cell, "1F3A5F", 0.5)
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
        p.line_spacing = 1.08
        r = p.add_run()
        r.text = htext
        r.font.size = Pt(7.5)
        r.font.bold = True
        r.font.color.rgb = C_WHITE
        set_east_asian_font(r)

    for ri, (mname, vals) in enumerate(data, start=1):
        c0 = tbl.cell(ri, 0)
        c0.fill.solid()
        c0.fill.fore_color.rgb = C_BG_LIGHT if ri % 2 == 0 else C_WHITE
        c0.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_cell_margins(c0, 0.06, 0.03, 0.02, 0.02)
        set_cell_border(c0, "D9D9D9", 0.5)
        p0 = c0.text_frame.paragraphs[0]
        r0 = p0.add_run()
        r0.text = mname
        r0.font.size = Pt(8.1)
        r0.font.bold = (mname == "Qwen3-ASR-1.7B")
        r0.font.color.rgb = C_BLACK
        set_east_asian_font(r0)

        for ci, v in enumerate(vals, start=1):
            bg_c, txt_c, bld = heat_color(v)
            cell = tbl.cell(ri, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg_c
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            set_cell_margins(cell, 0.02, 0.02, 0.02, 0.02)
            set_cell_border(cell, "D9D9D9", 0.5)
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            r = p.add_run()
            r.text = f"{v:.2f}"
            r.font.size = Pt(8.1)
            r.font.bold = bld
            r.font.color.rgb = txt_c
            set_east_asian_font(r)

    # Color legend strip
    add_textbox(slide, rx, 4.61, rw, 0.22,
                text="色阶说明：  ■ 深红 ≥80%（严重崩溃/幻觉超插）    ■ 粉红 45–80%    ■ 浅红 20–45%    ■ 浅绿 ≤10.5%（优势区）",
                font_size=7.4, color=C_SUB, margin=(0, 0, 0, 0))

    # Big η² diagnostic insight card
    add_rect(slide, rx, 4.89, rw, 0.86, fill=C_RED_PALE, border=C_RED_MID, border_pt=0.8)
    add_rect(slide, rx, 4.89, 0.06, 0.86, fill=C_RED, border=None)
    # Left big metric
    add_textbox(slide, rx + 0.16, 4.97, 1.55, 0.44,
                text="15.8×", font_size=24, bold=True, color=C_RED,
                align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_textbox(slide, rx + 0.14, 5.40, 1.60, 0.26,
                text="η² 误差解释力倍数", font_size=7.8, bold=True, color=C_RED_DARK,
                align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))
    add_rect(slide, rx + 1.82, 4.99, 0.012, 0.66, fill=C_RED_MID, border=None)
    tb_eta = add_textbox(slide, rx + 1.98, 4.95, rw - 2.12, 0.74, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_rich_para(
        tb_eta.text_frame,
        [("表 18 误差方差解释力（K=6 聚类）：", 8.6, True, C_BLACK),
         ("Qwen3-ASR 上 SURE-Tagger 聚类 ", 8.3, False, C_TEXT),
         ("η² = 0.348", 8.6, True, C_RED),
         ("（Whisper 达 ", 8.3, False, C_TEXT),
         ("0.366", 8.5, True, C_RED),
         ("），而同法基于 Caption 的聚类仅 ", 8.3, False, C_TEXT),
         ("0.022", 8.5, True, C_SUB),
         ("，几乎等同随机分组（0.005）。", 8.3, False, C_TEXT)],
        first=True, line_spacing=1.24, space_after=0
    )

    # Bottom concise takeaway row (cluster insights)
    add_rect(slide, rx, 5.84, rw, 0.62, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.75)
    tbt = add_textbox(slide, rx + 0.14, 5.88, rw - 0.26, 0.54, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_rich_para(
        tbt.text_frame,
        [("选型洞察：", 8.5, True, C_NAVY),
         ("模型在“易”簇均分接近，但在“难”簇剧烈分化——SenseVoiceSmall 在极短稀疏 C04 仅 18.18%，FunASR-Flash 在短噪含音乐 C05 仅 13.57%，而 Whisper 在 C04/C05 因幻觉重复插入飙至 104.55% / 130.43%。", 8.0, False, C_TEXT)],
        first=True, line_spacing=1.20, space_after=0
    )

    set_notes(slide, (
        "【实证二：跨数据集组合式 ASR 诊断】左边两张论文原图非常有冲击力：图 5 证明 10 个不同数据集的录音在声学属性空间里高度重叠；图 6 则展示组合条件叠加后，Qwen3-ASR 的错误率如何从单条件“短音频 47.6%”飙升至双条件“短音频 + 高非语音 83.8%”。\n"
        "右侧是我们把表 2 做成了原生可编辑热力矩阵：注意 C00–C05 这 6 个簇完全只用 23 个音频侧属性聚类，不包含任何数据集名、语种和文本。结果不同模型的隐蔽短板立刻无所遁形——Whisper 在 C05 甚至超插到 130.43%，Parakeet 在 C04/C05 全部 100%，而 Qwen3-ASR 虽然 C03 长纯净仅 5.12%，在 C04 同样跌到 86.36%。\n"
        "最硬的指标是误差方差解释力 η²：SURE-Tagger 聚类达到 0.348（Whisper 0.366），是 Caption 聚类 0.022 的 15.8 倍。"
    ))


def build_slide_10_data_selection(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="实证三：1 小时预算定向选数让 Qwen3-ASR 误差相对降 14.3%，随机与 Caption 选数反致退化",
        subtitle="诊断驱动靶向微调：在完全隔离的 10,000 条候选池中按簇误差平方加权无放回采样 B = 3,600 s，全参微调 1 epoch",
        page_num=10,
        chapter_idx=2,
        viewpoint_label="核心判断：",
        viewpoint_text="强基座进入低预算精细化调优阶段后，“选对 1 小时”远胜盲目扩大数据量；基于结构化误差画像的定向采样已成为防退化、降成本的关键杠杆。",
    )

    # Left 56%: High-DPI dual-panel matplotlib chart
    lx, lw = MARGIN_X, 6.95
    add_image_fit(
        slide, FIG_DIR / "chart_finetune_1h.png",
        x=lx, y=1.22, w=lw, h=4.48, pad=0.04,
        frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="数据来源：arXiv:2610.32198v2 表 3(a)（Qwen3-ASR-1.7B, 基线 5.50%）与 Appendix G 表 27（Whisper-small, 基线 36.84%）。"
    )

    # Bottom mini seed comparison card under chart
    add_rect(slide, lx, 5.76, lw, 0.70, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.75)
    tbm = add_textbox(slide, lx + 0.16, 5.81, lw - 0.30, 0.60, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_rich_para(
        tbm.text_frame,
        [("实验严谨性核验：", 8.8, True, C_NAVY),
         ("候选池 10,000 条与 1,000 条评测集完全不相交；Pool 策略全程零接触评测集及其错误；所有选数方案均重复 3 个随机种子并共享相同训练配方（Qwen3-ASR：2×RTX 4090, lr=2e-5, global bs=256, 1 epoch）。", 8.2, False, C_TEXT)],
        first=True, line_spacing=1.22, space_after=0
    )

    # Right 41%: Algorithm Box (Table 3b) + 3 numbered insights
    rx, rw = lx + lw + 0.28, CONTENT_W - lw - 0.28  # 5.143 in

    # Algorithm Box
    add_rect(slide, rx, 1.22, rw, 1.98, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.8)
    add_rect(slide, rx, 1.22, rw, 0.30, fill=C_NAVY, border=None)
    add_textbox(slide, rx + 0.14, 1.22, rw - 0.28, 0.30,
                text="表 3(b)｜预算约束下的靶向加权采样算法（WRSB）",
                font_size=8.8, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    algo_text = (
        "输入：候选池 P (10,000条), 表征 R, 策略 s ∈ {Eval, Pool}, 预算 B = 3600s\n"
        "1. if s == Eval:  复用评测集簇中心与误差  (M, r) ← (M_E, r_E)\n"
        "2. else (Pool):   独立聚类并由原模型估算  (M, r) ← ClusterScore(P, R)\n"
        "3. for 每个候选音频 x_i ∈ P:\n"
        "4.     g_i ← argmin_g d_tag( R(x_i), m_g )   // 最近声学条件簇\n"
        "5.     w_i ← ( r_{g_i} + 10⁻³ )²            // 簇误差平方加权\n"
        "6. S ← WRSB_B( P, {w_i} )                   // 无放回加权采样 1 小时"
    )
    add_textbox(slide, rx + 0.13, 1.56, rw - 0.24, 1.58,
                text=algo_text, font_size=7.7, color=C_BLACK, font_name=FONT_MONO,
                line_spacing=1.28, margin=(0, 0, 0, 0))

    # 3 numbered key takeaways
    takeaways = [
        ("1", "Pool 无泄漏反超 Eval（−14.3% vs −9.7%）",
         "Qwen3-ASR 上 Pool/SURE 不仅不偷看评测集，误差还低至 4.71% ± 0.08%（标准差仅 0.08%），波动远小于 Captioner（±1.02%），证明候选池原生分布与目标模型自诊断高度匹配。", C_RED),
        ("2", "强基座小预算严防“越训越差”",
         "盲采 Random (+12.3%)、Pool/Captioner (+12.4%)、Eval/Captioner (+24.4%) 全部大幅退化；当表征错判难例簇时，平方加权反而会放大噪声样本占比，造成负向迁移。", C_NAVY),
        ("3", "跨模型泛化验证（Whisper-small）",
         "弱基座上 Eval/SURE 相对降 14.1%（36.84%→31.65%），是唯一 3 种子全部胜过基线的方法；同时 Pool/SURE 仅降 2.6%，揭示弱基座池内自评存在误差失真边界（见下页）。", C_RED),
    ]
    ty = 3.34
    th = 0.98
    tgap = 0.10
    for num, head, desc, col in takeaways:
        add_rect(slide, rx, ty, rw, th, fill=C_WHITE, border=C_BORDER, border_pt=0.75)
        add_red_badge(slide, rx + 0.12, ty + 0.11, num, size=0.22, font_size=8.2)
        add_textbox(slide, rx + 0.40, ty + 0.08, rw - 0.52, 0.26,
                    text=head, font_size=9.2, bold=True, color=C_RED_DARK if col == C_RED else C_NAVY,
                    valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_textbox(slide, rx + 0.14, ty + 0.36, rw - 0.26, 0.56,
                    text=desc, font_size=8.0, color=C_TEXT, line_spacing=1.20, margin=(0, 0, 0, 0))
        ty += th + tgap

    set_notes(slide, (
        "【实证三：1 小时定向选数微调】这是整篇论文最惊艳的一张结果图。\n"
        "在完全隔离的 10,000 条候选池里，只给 1 小时（3,600 秒）微调预算，全参微调 Qwen3-ASR-1.7B：\n"
        "- 不微调基线是 5.50%；\n"
        "- 随机采 1 小时，升到 6.17%（+12.3%）；\n"
        "- 用 Captioner 聚类采，甚至飙到 6.83%（+24.4%）；\n"
        "- 而 Pool/SURE 无泄漏定向采样，精准砸到 4.71% ± 0.08%，相对下降 14.3%，且三个种子极度稳定！\n"
        "右侧表 3(b) 的采样公式非常简洁实用：核心就是 `w_i = (r_{g_i} + 10^-3)^2`，平方加权让高错误率簇拿到显著更高的采样概率。右下方也诚实地交代了 Whisper-small 的跨模型结果：Eval/SURE 同样降 14.1%，但 Pool/SURE 只降 2.6%，为我们下一页做批判性审视埋下伏笔。"
    ))


def build_slide_11_critique(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="深度审视：确证非“拒答套利”的同时，规模化落地需直面算力成本、池自评失真与长尾边界",
        subtitle="批判性验证与风险评估：核验评分公平性（排除 null 半信用分套利）并识别迁入生产环境的三大工程约束",
        page_num=11,
        chapter_idx=2,
        viewpoint_label="工程启示：",
        viewpoint_text="SURE-Tagger 的分数经得起“null 计 0 分”的压力测试；但在千万小时级工业语料上落地，必须先解决融合 LLM 蒸馏降本与弱基座误差校准两大瓶颈。",
    )

    # Left 49%: High-DPI null ablation chart
    lx, lw = MARGIN_X, 6.20
    add_image_fit(
        slide, FIG_DIR / "chart_null_ablation.png",
        x=lx, y=1.22, w=lw, h=4.48, pad=0.04,
        frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="出处：arXiv:2610.32198v2 Appendix D 表 12–13；在 null-as-zero 严苛口径下，SURE-Tagger 仅微降 1.37 pt。"
    )

    add_rect(slide, lx, 5.76, lw, 0.70, fill=C_RED_PALE, border=C_RED_MID, border_pt=0.75)
    add_rect(slide, lx, 5.76, 0.055, 0.70, fill=C_RED, border=None)
    tbn = add_textbox(slide, lx + 0.16, 5.80, lw - 0.28, 0.62, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_rich_para(
        tbn.text_frame,
        [("关键证伪结论：", 8.8, True, C_RED),
         ("Captioner 的 51.23% 严重依赖 null=1 的半信用分保护（78.3% 轴弃答），一旦将 null 计 0 分即崩塌至 12.83%；SURE-Tagger 仅 5.6% 拒答（L5 为 0.0%），在全部三种口径下均稳居第一（76.28% / 76.97% / 74.91%）。", 8.1, False, C_BLACK)],
        first=True, line_spacing=1.20, space_after=0
    )

    # Right 48%: 3 Risk -> Root Cause -> Mitigation Cards
    rx, rw = lx + lw + 0.28, CONTENT_W - lw - 0.28  # 5.893 in
    add_textbox(slide, rx, 1.18, rw, 0.26,
                text="工业化落地三大边界与破局方案（Risk → Mitigation）",
                font_size=10.0, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))

    risks = [
        (
            "边界一｜百万级标注吞吐与 LLM 调用成本", "高优先级", C_RED,
            "逐条音频调用 DeepSeek-V4-Pro 进行证据融合虽仅 1 次，但在十万/百万小时语料规模下仍面临 API 延迟与 Token 成本墙；论文亦将其列为未来重点。",
            "先以声学特征/轻量专家做粗筛与分桶，仅对难例及边界样本触发大模型融合；将融合裁决蒸馏为 7B/8B 本地开源模型，吞吐提升 10×+。"
        ),
        (
            "边界二｜弱基座池内自评失真与 L4 维度缺口", "中-高优先级", C_NAVY,
            "Whisper-small 上 Pool/SURE 仅降 2.6%（远低于 Eval 的 14.1%），表明弱模型自身在候选池估计的簇误差含噪；且 L4 副语言（情绪/口音）尚无评测轴。",
            "保留小型高质量“黄金诊断集”做簇误差先验校准，防止弱基座自评误导；迭代 Schema v2 补齐情绪、口音、方言强度等 L4 关键业务轴。"
        ),
        (
            "边界三｜上游专家级联误差与长尾小语种", "中优先级", C_NAVY,
            "现有路由依赖 FireRedLID、MOSS-Diarize 与 DiariZen；在极端强混响、多方言混合或冷门小语种下，前端证据失真可能连带诱发高比例 null 拒答。",
            "建立置信度门控与多专家投票机制，将高频 null 或跨专家强冲突样本自动推入主动学习与人工复核队列，持续回流微调专家感知器。"
        ),
    ]
    ry = 1.50
    rh = 1.56
    rgap = 0.17
    for rtitle, prio, col, rprob, rfix in risks:
        add_rect(slide, rx, ry, rw, rh, fill=C_WHITE, border=C_BORDER_STRONG, border_pt=0.75)
        add_rect(slide, rx, ry, 0.065, rh, fill=col, border=None)
        add_textbox(slide, rx + 0.17, ry + 0.11, rw - 1.35, 0.28,
                    text=rtitle, font_size=9.7, bold=True, color=C_BLACK,
                    valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        # Priority tag
        pp = add_rect(slide, rx + rw - 1.12, ry + 0.12, 0.96, 0.24,
                      fill=C_RED_PALE if col == C_RED else C_NAVY_PALE,
                      border=C_RED_MID if col == C_RED else C_NAVY_BORDER, border_pt=0.6)
        ptf = pp.text_frame
        ptf.vertical_anchor = MSO_ANCHOR.MIDDLE
        ptf.margin_left = ptf.margin_right = ptf.margin_top = ptf.margin_bottom = Inches(0)
        p = ptf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = prio
        r.font.size = Pt(7.6)
        r.font.bold = True
        r.font.color.rgb = col
        set_east_asian_font(r)

        tb = add_textbox(slide, rx + 0.17, ry + 0.44, rw - 0.30, 1.04, margin=(0, 0, 0, 0))
        add_rich_para(
            tb.text_frame,
            [("风险成因：", 8.4, True, C_SUB), (rprob, 8.2, False, C_TEXT)],
            first=True, line_spacing=1.20, space_after=5.0
        )
        add_rich_para(
            tb.text_frame,
            [("破局建议：", 8.4, True, col), (rfix, 8.2, False, C_BLACK)],
            line_spacing=1.20, space_after=0
        )
        ry += rh + rgap

    set_notes(slide, (
        "【深度审视与批判】做技术洞察不能只报喜不报忧。\n"
        "左侧先回应一个非常尖锐的质疑：Tag-Bench 里 null 给 1 分，SURE-Tagger 的高分是不是靠“不会就弃答”刷出来的？表 12 和表 13 直接否定了这一点——真正在靠弃答混半信用分的是 Captioner（78.3% 弃答，改成 null=0 直接掉到 12.83%）；SURE-Tagger 拒答率只有 5.6%，改成 null=0 依然有 74.91%，货真价实。\n"
        "右侧列出我们从论文附录和工程实战角度提炼的三大落地边界：第一是百万小时级别的融合 LLM 算力/Token 成本，建议粗筛+蒸馏；第二是 Whisper 上暴露出的弱基座自评失真和 L4 副语言缺口；第三是极端方言/小语种下前端专家的级联误差。"
    ))


def build_slide_12_roadmap(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="落地策略：借鉴 SURE-Tagger 范式构建“诊断—选数—合成—迭代”语音大模型工程飞轮",
        subtitle="企业级执行路线图：从产业实证出发，分三阶段完成白盒诊断基座、靶向数据飞轮与全模态合成补盲",
        page_num=12,
        chapter_idx=2,
        viewpoint_label="战略总结：",
        viewpoint_text="把离线语音标注升级为“显式三态、可组合查询、可驱动选数”的数据资产底座，是语音大模型在后训练时代持续降本增效的胜负手。",
        footer_source="参考：SURE-Tagger (arXiv:2610.32198v2) & 思必驰实战模型 AISpeech/aispeech-ASR-pro-1212-hf（Hugging Face 公开模型卡，2026年10月）",
    )

    # Top Industry Validation Strip
    add_rect(slide, MARGIN_X, 1.16, CONTENT_W, 0.56, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.8)
    add_rect(slide, MARGIN_X, 1.16, 0.065, 0.56, fill=C_NAVY, border=None)
    tbi = add_textbox(slide, MARGIN_X + 0.18, 1.18, CONTENT_W - 0.34, 0.52, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_rich_para(
        tbi.text_frame,
        [("产业实战已验证  ", 9.4, True, C_RED),
         ("AISpeech / SJTU X-LANCE 公开系统 ", 8.8, True, C_BLACK),
         ("aispeech-ASR-pro-1212-hf", 8.6, True, C_NAVY),
         ("：主干 ", 8.8, False, C_TEXT),
         ("aispeech-ASR-1206-hf", 8.6, True, C_NAVY),
         (" 采用 SURE-Tagger 筛选英文语料进行全参 SFT + GSPO 强化学习（READ 奖励），单模型 Public-7 WER 达 ", 8.8, False, C_TEXT),
         ("4.74%", 10.2, True, C_RED),
         ("。", 8.8, False, C_TEXT)],
        first=True, line_spacing=1.12, space_after=0
    )

    # Main area: Left clean flywheel graphic (text-free) + Right 3-phase roadmap with Governance Gates
    fx, fy, fw, fh = MARGIN_X, 1.92, 2.55, 4.44
    add_rect(slide, fx, fy, fw, fh, fill=C_WHITE, border=C_BORDER_STRONG, border_pt=0.8)
    add_rect(slide, fx, fy, fw, 0.05, fill=C_NAVY, border=None)
    add_textbox(slide, fx + 0.12, fy + 0.14, fw - 0.24, 0.28,
                text="语音数据闭环飞轮", font_size=10.5, bold=True, color=C_BLACK,
                align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))
    add_image_fit(
        slide, FIG_DIR / "gen_flywheel_visual.png",
        x=fx + 0.10, y=fy + 0.44, w=fw - 0.20, h=2.36, pad=0.04,
        frame_border=None, frame_fill=C_WHITE
    )
    # 4 crisp native flywheel step captions below emblem
    fl_steps = [
        ("① 标注建档", "5 层 Schema + 显式 null", C_NAVY),
        ("② 切片诊断", "跨库聚类 + 合取查询", C_RED),
        ("③ 靶向选数", "簇误差平方加权采样", C_NAVY),
        ("④ 微调回流", "更新权重 + 合成补盲", C_RED),
    ]
    sy = fy + 2.90
    for st, sd, col in fl_steps:
        add_rect(slide, fx + 0.16, sy, fw - 0.32, 0.32, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.6)
        add_rect(slide, fx + 0.16, sy, 0.045, 0.32, fill=col, border=None)
        tbfl = add_textbox(slide, fx + 0.26, sy, fw - 0.44, 0.32, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_rich_para(
            tbfl.text_frame,
            [(f"{st}  ", 8.3, True, col), (sd, 7.8, False, C_SUB)],
            first=True, line_spacing=1.0, space_after=0
        )
        sy += 0.36

    # Right 3-phase roadmap columns + Gate diamonds
    rx0, rw_total = fx + fw + 0.24, CONTENT_W - fw - 0.24  # 9.583 in
    pw, pgap = (rw_total - 0.44) / 3, 0.22  # ~3.048 in each
    phases = [
        (
            "短期 · 0–1 个月", "阶段一：白盒诊断基座", C_NAVY, "Gate 1",
            "建立内部“可解释诊断仪表盘”",
            "• 引入 Schema 精简版（L1/L2/L3/L5）\n• 接入 LID/Diarize/AED 轻量专家流水线\n• 对内部黄金评测集完成全量建档与聚类",
            "• 新增语种冲突校验规则（>90%阈值）\n• 构建按场景条件的 WER/CER 热力看板",
            "• 关键 15+ 轴覆盖率 ≥ 90%\n• 聚类误差解释力 η² ≥ 0.25\n• 准确识别 Top-3 崩溃条件簇"
        ),
        (
            "中期 · 1–3 个月", "阶段二：靶向数据飞轮", C_RED, "Gate 2",
            "打通“诊断 → 选数 → 微调”闭环",
            "• 蒸馏 7B/8B 本地融合模型替代昂贵 API\n• 对百万级无标注/弱标注池分级打标\n• 落地 WRSB 误差平方加权采样器",
            "• 与现有 SFT / RL 训练管道解耦对接\n• 接入黄金诊断集误差先验防自评失真",
            "• 单条打标成本降 ≥ 80%\n• 同等 1h–10h 预算相对随机降错 ≥ 10%\n• 3 种子方差显著收敛（<1%）"
        ),
        (
            "长期 · 3–6 个月", "阶段三：合成补盲与全模态扩展", C_NAVY, "Gate 3",
            "稀缺场景可控生成与多任务复用",
            "• 扩展 Schema v2 补齐 L4 情感/口音/方言\n• 引入智能体可控合成管线补齐极短/高重叠长尾\n• 统一服务 ASR、SER、说话人、Audio-LLM",
            "• 构建“真实实测+合成日志”双源校准库\n• 建立高频 null 样本主动学习回流机制",
            "• 极端长尾簇（C04/C05类）WER 降 ≥ 25%\n• 线上 Badcase 复现与修复周期缩短 50%\n• 一套标签支撑 ≥ 3 类下游任务"
        ),
    ]

    for i, (ptime, ptitle, col, gate, pgoal, core_act, eng_chg, kpi) in enumerate(phases):
        px = rx0 + i * (pw + pgap)
        add_rect(slide, px, fy, pw, fh, fill=C_WHITE, border=C_BORDER_STRONG, border_pt=0.8)
        # Header band
        add_rect(slide, px, fy, pw, 0.56, fill=col, border=None)
        add_textbox(slide, px + 0.14, fy + 0.05, pw - 0.28, 0.20,
                    text=ptime, font_size=8.0, bold=False, color=C_WHITE, margin=(0, 0, 0, 0))
        add_textbox(slide, px + 0.14, fy + 0.24, pw - 0.28, 0.28,
                    text=ptitle, font_size=10.3, bold=True, color=C_WHITE,
                    valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

        # Goal ribbon
        add_rect(slide, px + 0.10, fy + 0.66, pw - 0.20, 0.30,
                 fill=C_RED_PALE if col == C_RED else C_NAVY_PALE, border=None)
        add_textbox(slide, px + 0.16, fy + 0.66, pw - 0.32, 0.30,
                    text=pgoal, font_size=8.2, bold=True, color=col,
                    valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

        # 3 structured rows
        sec_defs = [
            ("核心抓手", core_act, 1.05, 1.32),
            ("工程改造点", eng_chg, 2.42, 0.78),
            ("量化验收口径（" + gate + "）", kpi, 3.25, 1.02),
        ]
        for stitle, sbody, sy_off, sh_val in sec_defs:
            add_textbox(slide, px + 0.13, fy + sy_off, pw - 0.26, 0.22,
                        text=stitle, font_size=8.3, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
            add_rect(slide, px + 0.13, fy + sy_off + 0.21, pw - 0.26, 0.01, fill=C_BORDER, border=None)
            add_textbox(slide, px + 0.13, fy + sy_off + 0.25, pw - 0.26, sh_val - 0.24,
                        text=sbody, font_size=7.9, color=C_TEXT, line_spacing=1.22, margin=(0, 0, 0, 0))

        # Governance Gate Diamond between columns
        if i < 2:
            gx = px + pw + (pgap - 0.22) / 2
            gy = fy + 0.18
            add_diamond(slide, gx, gy, 0.22, 0.22, color=C_RED)
            add_textbox(slide, gx - 0.14, gy + 0.24, 0.50, 0.20,
                        text=f"G{i+1}", font_size=7.2, bold=True, color=C_RED,
                        align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))

    set_notes(slide, (
        "【落地策略与总结】最后一页把论文研究转化为可执行、可验收的企业级路线图。\n"
        "最上方是我们核实到的产业落地证据：思必驰和交大 X-LANCE 已经把 SURE-Tagger 用在了公开最强系统 `aispeech-ASR-pro-1212-hf` 的主力底座 `aispeech-ASR-1206-hf` 上，做 SFT + GSPO 强化学习，单模型 Public-7 WER 做到 4.74%。\n"
        "右侧按 0–1 月、1–3 月、3–6 月拆出三个阶段，并在阶段之间设置治理门禁（G1/G2）：\n"
        "- 短期先做轻量白盒诊断基座，看清现有模型的 Top-3 崩溃条件；\n"
        "- 中期核心攻克蒸馏降本与加权采样闭环，验证同等小预算下稳定降错 ≥10%；\n"
        "- 长期扩展 L4 副语言轴并接入智能体可控合成补盲，让一套结构化标签底座同时赋能 ASR、情感识别和全模态音频大模型。\n"
        "感谢聆听，欢迎讨论！"
    ))


def main() -> None:
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    build_slide_01_cover(prs)
    build_slide_02_agenda(prs)
    build_slide_03_challenges(prs)
    build_slide_04_landscape(prs)
    build_slide_05_schema(prs)
    build_slide_06_pipeline(prs)
    build_slide_07_tagbench(prs)
    build_slide_08_annotation_results(prs)
    build_slide_09_compositional_eval(prs)
    build_slide_10_data_selection(prs)
    build_slide_11_critique(prs)
    build_slide_12_roadmap(prs)

    OUT_PPTX.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(OUT_PPTX))
    print(f"Saved PPTX: {OUT_PPTX} ({OUT_PPTX.stat().st_size:,} bytes, {len(prs.slides)} slides)")


if __name__ == "__main__":
    main()
