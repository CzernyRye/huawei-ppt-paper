#!/usr/bin/env python3
"""Build a 12-slide native editable Huawei-style PPTX for READ (arXiv:2606.04680v2, NO speaker notes)."""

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
OUT_PPTX = BASE_DIR / "READ_论文深度洞察.pptx"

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

FOOTER_DEFAULT = "来源：Li et al., Read What You Hear (READ), Interspeech 2026 (arXiv:2606.04680v2) · 上海交通大学 X-LANCE Lab"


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


def set_cell_margins(cell, l: float = 0.055, r: float = 0.055, t: float = 0.03, b: float = 0.03) -> None:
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
        text=title, font_size=14.6, bold=True, color=C_BLACK,
        align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.05,
        margin=(0.0, 0.02, 0.0, 0.0)
    )
    if chapter_idx is not None:
        add_chapter_nav(slide, chapter_idx)

    add_textbox(
        slide, MARGIN_X, 0.65, CONTENT_W, 0.27,
        text=subtitle, font_size=9.2, color=C_SUB,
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
            [(viewpoint_label, 9.6, True, C_RED), (viewpoint_text, 9.2, False, C_BLACK)],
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


def add_arrow_down(slide, x: float, y: float, w: float = 0.16, h: float = 0.18, color: RGBColor = C_NAVY):
    sh = slide.shapes.add_shape(MSO_SHAPE.DOWN_ARROW, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid()
    sh.fill.fore_color.rgb = color
    sh.line.fill.background()
    remove_shadow(sh)
    return sh


def add_pill(slide, x: float, y: float, w: float, h: float, text: str,
             fg: RGBColor = C_RED, bg: RGBColor = C_RED_PALE,
             border: RGBColor = C_RED_MID, font_size: float = 7.6):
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
                     border_hex: str = "D9D9D9", pad_lr: float = 0.045, pad_tb: float = 0.025) -> None:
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
    p.line_spacing = 1.08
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
                text="前沿语音论文深度洞察 · INTERSPEECH 2026",
                font_size=10.6, bold=True, color=C_RED, margin=(0, 0, 0, 0))

    tb = add_textbox(slide, 0.72, 1.48, 6.45, 2.05, margin=(0, 0, 0, 0))
    add_rich_para(tb.text_frame, [("READ 论文深度洞察", 33.5, True, C_BLACK)],
                  first=True, line_spacing=1.12, space_after=8)
    add_rich_para(tb.text_frame, [("用逆向 TTS 声学差异\n重构无参考 ASR 评估", 22.5, True, C_BLACK)],
                  line_spacing=1.28, space_after=0)

    add_rect(slide, 0.72, 3.68, 1.70, 0.055, fill=C_RED, border=None)

    add_textbox(slide, 0.72, 3.92, 6.35, 0.72,
                text="Read What You Hear: Reference-Free Hypotheses Evaluation with Acoustic Discrepancy\nZhihan Li, Hankun Wang, Yiwei Guo, Bohan Li, Xie Chen, Kai Yu* · arXiv:2606.04680v2\n上海交通大学 X-LANCE Lab · 教育部人工智能重点实验室",
                font_size=9.5, color=C_SUB, line_spacing=1.40, margin=(0, 0, 0, 0))

    cards = [
        ("零额外训练", "冻结 CosyVoice2 即插即用"),
        ("最高 -21.46%", "N-Best 重打分相对降错"),
        ("r = 0.8539", "0 dB 强噪与 WER 相关性"),
    ]
    cw, gap = 2.00, 0.16
    for i, (k, v) in enumerate(cards):
        cx = 0.72 + i * (cw + gap)
        add_rect(slide, cx, 5.05, cw, 0.84, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.75)
        add_rect(slide, cx, 5.05, cw, 0.05, fill=C_RED if i == 1 else C_NAVY, border=None)
        add_textbox(slide, cx + 0.12, 5.19, cw - 0.24, 0.32, text=k, font_size=13.0, bold=True,
                    color=C_RED_DARK if i == 1 else C_NAVY, margin=(0, 0, 0, 0))
        add_textbox(slide, cx + 0.12, 5.53, cw - 0.24, 0.26, text=v, font_size=7.9, color=C_SUB, margin=(0, 0, 0, 0))

    add_image_fit(slide, FIG_DIR / "cover_read_visual.png", 7.35, 1.15, 5.45, 4.75,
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
        title="核心结论与报告脉络：补齐贝叶斯公式中缺失的声学项",
        subtitle="以“以合成做分析（Analysis-by-Synthesis）”为核心思想，把冻结 AR TTS 变成无参考、帧级可定位的声学裁判",
        page_num=2,
        viewpoint_label="核心判断｜",
        viewpoint_text="READ 不改 ASR 模型、不需真值标注、不依赖错标训练，单靠 TTS 的声学先验即可在清洁与极端噪声下实现显著精炼收益。",
    )

    # Executive thesis banner
    add_rect(slide, MARGIN_X, 1.18, CONTENT_W, 1.18, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.85)
    add_rect(slide, MARGIN_X, 1.18, 0.075, 1.18, fill=C_NAVY, border=None)
    add_textbox(slide, MARGIN_X + 0.24, 1.29, 2.2, 0.26, text="一句话核心洞见",
                font_size=9.5, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    tb = add_textbox(slide, MARGIN_X + 0.24, 1.56, CONTENT_W - 0.50, 0.72, margin=(0, 0, 0, 0))
    add_rich_para(tb.text_frame, [
        ("传统无参考评估长期偏科语言先验 ", 11.2, False, C_TEXT),
        ("P(text)", 11.0, True, C_NAVY),
        (" 而忽视声学似然 ", 11.2, False, C_TEXT),
        ("P(speech | text)", 11.0, True, C_RED),
        ("。READ 利用预训练离散自回归 TTS（", 11.2, False, C_TEXT),
        ("CosyVoice2", 10.8, True, C_NAVY),
        ("）在 Teacher-Forcing 模式下计算 ", 11.2, False, C_TEXT),
        ("−log P(y_t | x, y_<t)", 10.8, True, C_RED),
        ("，首次得到与语音帧严格对齐、具备强局部性的声学差异图谱，打通评估、定位与多系统融合闭环。", 11.2, False, C_TEXT),
    ], first=True, line_spacing=1.32, space_after=0)

    # 3 chapter roadmap cards
    chapters = [
        ("01", "洞察分析", "第 3–4 页", C_NAVY, [
            "拆解无参考评估四大痛点：过度自信、LM 失明、粒度粗、ROVER 易崩",
            "对比参考 WER、置信度、LM、QE 与 READ 范式差异",
            "建立贝叶斯视角下声学接地的不可替代性",
        ]),
        ("02", "技术解构", "第 5–7 页", C_RED, [
            "推导 Eq.(1)–(2) 帧级条件似然与时域局部性原理",
            "解析 Eq.(3)–(4) 内部自注意力单调对齐（DP）与案例峰值定位",
            "拆解句级重打分、片段级融合（>98%降READ）与 R+.",
        ]),
        ("03", "实证与落地", "第 8–12 页", C_NAVY, [
            "验证 Fig.3 强相关性：Clean 0.7213 → 0 dB 0.8539",
            "量化 8 库 N-Best（最高 -21.46%）与 0 dB 抗噪反超",
            "复盘思必驰 1206/1212 双轨演化、局限与 3 阶段路线",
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

    # Bottom 4 KPI summary cards
    kpis = [
        ("−21.46%", "SPGI-val N-Best 降幅", "4.24% → 3.33%（8 库全胜）", C_RED),
        ("8.22 vs 20.84", "TALCS 混语系统融合 MER", "READ-Seg 逆转 ROVER 崩溃", C_NAVY),
        ("4.87 vs 11.53", "0 dB LS-clean 极限 WER", "较最优单系统 6.81% 仍降 28.5%", C_RED),
        (">98%", "片段级合并一致性", "逐段同时实现 READ 下降", C_NAVY),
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
        title="无参考 ASR 评估长期失明于声学信号，极易在噪声与混语下失效",
        subtitle="真实部署没有 ground-truth 标注，现有打分与投票机制在复杂声学和系统性能悬殊场景下频繁失灵",
        page_num=3,
        chapter_idx=0,
        viewpoint_label="问题定义｜",
        viewpoint_text="ASR 评估与融合的瓶颈不在“语言不够通顺”，而在缺乏一个脱离单模型黑盒、直接忠实于原始语音信号的无参考声学判据。",
    )

    # Left panel: Real empirical failure evidence
    lx, lw = MARGIN_X, 5.35
    add_rect(slide, lx, 1.18, lw, 5.18, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.8)
    add_rect(slide, lx, 1.18, lw, 0.38, fill=C_NAVY, border=None)
    add_textbox(slide, lx + 0.16, 1.18, lw - 0.32, 0.38, text="实证痛点：现有评估与融合机制在论文基准上的典型失灵",
                font_size=9.5, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    # Evidence block 1: Bayes imbalance formula
    add_rect(slide, lx + 0.18, 1.72, lw - 0.36, 1.02, fill=C_WHITE, border=C_NAVY_BORDER, border_pt=0.75)
    add_textbox(slide, lx + 0.30, 1.80, lw - 0.60, 0.24, text="贝叶斯拆解失衡：长期只有 LM，缺少声学项",
                font_size=8.7, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    add_textbox(slide, lx + 0.30, 2.08, lw - 0.60, 0.32,
                text="P(text | speech)  ∝  P(speech | text)  ×  P(text)",
                font_size=10.5, bold=True, color=C_BLACK, font_name=FONT_MONO, align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))
    add_pill(slide, lx + 1.78, 2.43, 1.65, 0.22, "长期缺失 · 声学接地", fg=C_RED, bg=C_RED_PALE, border=C_RED_MID, font_size=6.9)
    add_pill(slide, lx + 3.56, 2.43, 1.40, 0.22, "LM Rescoring 偏重", fg=C_NAVY, bg=C_NAVY_PALE, border=C_NAVY_BORDER, font_size=6.9)

    # Evidence block 2: ROVER collapse stats
    add_rect(slide, lx + 0.18, 2.90, lw - 0.36, 1.72, fill=C_WHITE, border=C_BORDER, border_pt=0.75)
    add_textbox(slide, lx + 0.30, 2.98, lw - 0.60, 0.24, text="ROVER 投票崩盘案例（论文 Table 2 & Table 3 实测）",
                font_size=8.7, bold=True, color=C_RED_DARK, margin=(0, 0, 0, 0))

    bars = [
        ("TALCS 清洁混语", "最优单系统 Qwen2.5-Omni", 9.21, "ROVER 投票", 20.84, 24.0),
        ("LS-clean (0 dB)", "最优单系统", 6.81, "ROVER 投票", 11.53, 14.0),
        ("TEDLIUM3 (0 dB)", "最优单系统", 7.98, "ROVER 投票", 14.31, 17.0),
    ]
    for idx, (sc, blab, bv, rlab, rv, vmax) in enumerate(bars):
        by = 3.32 + idx * 0.43
        add_textbox(slide, lx + 0.30, by, 1.38, 0.30, text=sc, font_size=7.8, bold=True, color=C_TEXT,
                    valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        bw_max = 2.65
        bw1 = (bv / vmax) * bw_max
        bw2 = (rv / vmax) * bw_max
        add_rect(slide, lx + 1.72, by + 0.02, bw1, 0.11, fill=C_NAVY, border=None)
        add_textbox(slide, lx + 1.76 + bw1, by - 0.02, 0.65, 0.17, text=f"{bv:.2f}%",
                    font_size=6.8, color=C_NAVY, bold=True, margin=(0, 0, 0, 0))
        add_rect(slide, lx + 1.72, by + 0.17, bw2, 0.11, fill=C_RED, border=None)
        add_textbox(slide, lx + 1.76 + bw2, by + 0.13, 0.90, 0.17, text=f"{rv:.2f}% (恶化)",
                    font_size=6.8, color=C_RED_DARK, bold=True, margin=(0, 0, 0, 0))

    # Evidence block 3: Whisper N-Best gap
    add_rect(slide, lx + 0.18, 4.78, lw - 0.36, 1.40, fill=C_WHITE, border=C_BORDER, border_pt=0.75)
    add_textbox(slide, lx + 0.30, 4.86, lw - 0.60, 0.24, text="N-Best 内部巨大潜力未释放（Whisper large-v3 Top-5）",
                font_size=8.7, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    gaps = [
        ("SPGI-val", "4.24%", "2.15%", "−49.3% 潜能"),
        ("TALCS-test", "18.94%", "13.07%", "−31.0% 潜能"),
        ("SWBD-test", "15.02%", "10.51%", "−30.0% 潜能"),
        ("ASRU-test", "9.96%", "6.20%", "−37.8% 潜能"),
    ]
    for i, (ds, t1, orc, pct) in enumerate(gaps):
        gx = lx + 0.30 + (i % 2) * 2.40
        gy = 5.18 + (i // 2) * 0.45
        add_rect(slide, gx, gy, 2.26, 0.38, fill=C_BG_GRAY, border=C_BORDER, border_pt=0.55)
        tb = add_textbox(slide, gx + 0.08, gy, 2.12, 0.38, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_rich_para(tb.text_frame, [
            (f"{ds}  ", 7.4, True, C_BLACK),
            (f"{t1}→{orc} ", 7.2, False, C_SUB),
            (pct, 7.0, True, C_RED_DARK),
        ], first=True, line_spacing=1.05, space_after=0)

    # Right panel: 4 numbered challenge cards
    rx = lx + lw + 0.24
    rw = CONTENT_W - lw - 0.24
    challenges = [
        ("1", "无真值盲评校准失真（Confidence Overconfidence）",
         "ASR 解码器内部后验置信度完全依赖模型自身表征，遇到域外口音、噪音声学模糊或错误路径时常出现过度自信，无法可靠跨系统横向对比。",
         "痛点：内部信号不能自证清白", C_NAVY),
        ("2", "纯文本语言模型对声学证据完全失明（LM Blindness）",
         "外部 LM Rescoring 仅评估句法与词频流畅度，面对“语法通顺但读错音/漏词/同音混淆”的声学幻觉往往反而给予更高分数。",
         "痛点：只看流畅度不听声音", C_RED),
        ("3", "有监督 QE 缺乏细粒度错词定位与泛化能力",
         "eWER 等质量估计模型依赖错标训练集拟合整句标量错误率，难以跨 ASR 架构迁移，更无法告知“哪一帧、哪一个词”与语音失配。",
         "痛点：黑盒整句打分难诊断", C_NAVY),
        ("4", "强噪声与中英混语下判别式融合极其脆弱",
         "ROVER 词级投票缺乏声学裁决力：当某个候选系统在混语（NeMo 在 TALCS 44.47%）或 0 dB 噪声下崩溃时，错误票数会直接污染最终结果。",
         "痛点：缺乏抗噪声学锚点", C_RED),
    ]
    ch_h = 1.18
    ch_gap = 0.15
    for i, (num, title_c, desc, tag, acc) in enumerate(challenges):
        cy = 1.18 + i * (ch_h + ch_gap)
        add_rect(slide, rx, cy, rw, ch_h, fill=C_WHITE, border=C_BORDER, border_pt=0.8)
        add_rect(slide, rx, cy, 0.06, ch_h, fill=acc, border=None)
        add_badge(slide, rx + 0.18, cy + 0.18, num, size=0.28, bg=acc, font_size=9.5)
        add_textbox(slide, rx + 0.56, cy + 0.15, rw - 0.72, 0.28, text=title_c,
                    font_size=10.1, bold=True, color=C_BLACK, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_textbox(slide, rx + 0.56, cy + 0.45, rw - 0.72, 0.46, text=desc,
                    font_size=8.3, color=C_TEXT, line_spacing=1.22, margin=(0, 0, 0, 0))
        add_pill(slide, rx + 0.56, cy + 0.90, 2.35, 0.21, tag, fg=acc,
                 bg=C_RED_PALE if acc == C_RED else C_NAVY_PALE,
                 border=C_RED_MID if acc == C_RED else C_NAVY_BORDER, font_size=6.9)


def build_slide_04_taxonomy(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="READ 将评估范式从“判别打分”转向“逆向生成声学接地”",
        subtitle="同时横跨参考评估（Reference-based）与无参考外部评估（Reference-free External），直接赋能三类假设精炼",
        page_num=4,
        chapter_idx=0,
        viewpoint_label="范式跃迁｜",
        viewpoint_text="与需错标训练的 QE 或只看文本的 LM 不同，READ 把开源 AR TTS 转化为零训练、模型无关的声学证据验证器。",
    )

    # Top row: Original Fig 1 + core takeaway box
    add_image_fit(
        slide, FIG_DIR / "fig1_taxonomy.png",
        MARGIN_X, 1.18, 8.25, 2.66,
        pad=0.07, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="图 1（论文原图）：READ 在参考评估、无参考评估与下游假设精炼（N-Best / 系统融合 / 纠错）中的全景定位。",
        caption_h=0.24, caption_size=7.3,
    )

    rx, rw = MARGIN_X + 8.45, CONTENT_W - 8.45
    add_rect(slide, rx, 1.18, rw, 2.42, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.8)
    add_rect(slide, rx, 1.18, rw, 0.055, fill=C_RED, border=None)
    add_textbox(slide, rx + 0.18, 1.32, rw - 0.36, 0.28, text="READ 为何能同时兼容两大象限？",
                font_size=10.0, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    tb = add_textbox(slide, rx + 0.18, 1.66, rw - 0.36, 1.82, margin=(0, 0, 0, 0))
    pts = [
        ("无参考评估：", "直接对比假设文本 x 与原始语音 y，按 −log P_θ(y|x) 对任意多条候选排序。"),
        ("有参考诊断：", "当存在 GT 时，比较 READ(hyp,y) − READ(GT,y)，量化声学误差严重度。"),
        ("逆向零训练：", "无需针对 Whisper、NeMo 或目标语料微调，评估能力完全源自 TTS 预训练声学先验。"),
        ("与生成纠错互补：", "LLM 纠错跳过显式评估；READ 提供可解释、可追溯的误差定位信号。"),
    ]
    for i, (h, b) in enumerate(pts):
        add_rich_para(tb.text_frame, [("▸ ", 8.4, True, C_RED), (h, 8.3, True, C_BLACK), (b, 8.2, False, C_TEXT)],
                      first=(i == 0), line_spacing=1.22, space_after=5)

    # Bottom row: 5-method comparison matrix table
    add_textbox(slide, MARGIN_X, 3.92, 6.5, 0.26, text="表：五类 ASR 假设评估范式系统对比",
                font_size=9.5, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))

    headers = ["评估范式", "是否需真值", "是否看语音", "额外训练", "定位粒度", "抗噪/跨模型表现", "核心局限"]
    rows = [
        ["WER / 语义距离", "需要 GT", "否（纯文本）", "否", "词级对齐", "—（仅离线基准）", "真实部署无真值可用"],
        ["ASR 内部置信度", "否", "隐式（内部）", "否", "词/句级", "较弱（易过度自信）", "强绑定单模型，跨系统难比"],
        ["外部 LM 重打分", "否", "否（纯文本）", "预训练 LM", "词/句级", "弱（忽略声学失配）", "偏向语法通顺，漏放同音幻觉"],
        ["有监督 QE（如 eWER）", "否（推理）", "是", "是（需错标）", "多为整句", "受训练域分布限制", "泛化依赖错标语料，难定位"],
        ["READ（本文）", "否（可选 GT）", "是（显式似然）", "零训练", "帧级→片段级", "强（0 dB r=0.8539）", "不区分 S/D/I；偏重声学项"],
    ]
    tbl_shape = slide.shapes.add_table(len(rows) + 1, 7, Inches(MARGIN_X), Inches(4.22),
                                       Inches(CONTENT_W), Inches(2.22))
    tbl = tbl_shape.table
    col_w = [1.85, 1.15, 1.35, 1.15, 1.25, 2.05, 3.573]
    for ci, cw in enumerate(col_w):
        tbl.columns[ci].width = Inches(cw)

    tbl.rows[0].height = Inches(0.36)
    for ci, h in enumerate(headers):
        style_table_cell(tbl.cell(0, ci), h, size=8.3, bold=True, color=C_WHITE, bg=C_NAVY,
                         align=PP_ALIGN.CENTER if ci in (1, 2, 3, 4) else PP_ALIGN.LEFT, border_hex="1F3A5F")

    for ri, rdata in enumerate(rows):
        is_read = (ri == len(rows) - 1)
        tbl.rows[ri + 1].height = Inches(0.37)
        bg = C_RED_PALE if is_read else (C_BG_LIGHT if ri % 2 == 1 else C_WHITE)
        for ci, val in enumerate(rdata):
            fg = C_RED_DARK if (is_read and ci in (0, 3, 4, 5)) else (C_BLACK if is_read else C_TEXT)
            style_table_cell(
                tbl.cell(ri + 1, ci), val, size=8.0,
                bold=(is_read and ci in (0, 3, 4, 5)) or (ci == 0),
                color=fg, bg=bg,
                align=PP_ALIGN.CENTER if ci in (1, 2, 3, 4) else PP_ALIGN.LEFT,
                border_hex="F6C8CA" if is_read else "D9D9D9",
            )


def build_slide_05_formulation(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="以合成做分析：冻结 AR TTS 逐帧输出可解释声学差异序列",
        subtitle="将任意 (假设文本 x, 离散语音 token y) 输入 Teacher-Forcing 因果 Transformer，负对数似然直接化作失配警报",
        page_num=5,
        chapter_idx=1,
        viewpoint_label="数学本质｜",
        viewpoint_text="READ(x, y) 精确等价于整句语音的条件负对数似然 −log P_θ(y | x)；逐帧项 READ_t 天然具备强时域局部性。",
    )

    # Left: Native architectural flow + Eq (1) & (2)
    lx, lw = MARGIN_X, 7.25
    add_rect(slide, lx, 1.18, lw, 5.20, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.8)
    add_rect(slide, lx, 1.18, lw, 0.36, fill=C_NAVY, border=None)
    add_textbox(slide, lx + 0.16, 1.18, lw - 0.32, 0.36, text="READ 计算流程：冻结 CosyVoice2 的 Teacher-Forcing 前向评估",
                font_size=9.3, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    # Input boxes
    add_rect(slide, lx + 0.24, 1.76, 1.85, 0.72, fill=C_WHITE, border=C_NAVY_BORDER, border_pt=0.9)
    add_textbox(slide, lx + 0.32, 1.83, 1.69, 0.24, text="ASR 候选假设文本 x", font_size=8.4, bold=True, color=C_NAVY, align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))
    add_textbox(slide, lx + 0.32, 2.09, 1.69, 0.28, text="X = (x₁, x₂, …, xₙ)", font_size=8.2, color=C_SUB, font_name=FONT_MONO, align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))

    add_rect(slide, lx + 0.24, 2.66, 1.85, 0.72, fill=C_WHITE, border=C_NAVY_BORDER, border_pt=0.9)
    add_textbox(slide, lx + 0.32, 2.73, 1.69, 0.24, text="原始语音离散 Token y", font_size=8.4, bold=True, color=C_NAVY, align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))
    add_textbox(slide, lx + 0.32, 2.99, 1.69, 0.28, text="Y = (y₁, y₂, …, yₜ)", font_size=8.2, color=C_SUB, font_name=FONT_MONO, align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))

    add_arrow_right(slide, lx + 2.15, 2.05, 0.22, 0.14, C_NAVY)
    add_arrow_right(slide, lx + 2.15, 2.95, 0.22, 0.14, C_NAVY)

    # Center frozen AR TTS block
    add_rect(slide, lx + 2.44, 1.76, 2.35, 1.62, fill=C_NAVY_PALE, border=C_NAVY, border_pt=1.3)
    add_pill(slide, lx + 2.94, 1.88, 1.35, 0.22, "参数冻结 · 零微调", fg=C_WHITE, bg=C_NAVY, border=C_NAVY, font_size=6.8)
    add_textbox(slide, lx + 2.54, 2.18, 2.15, 0.28, text="离散 AR TTS（CosyVoice2）", font_size=8.8, bold=True, color=C_BLACK, align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))
    add_textbox(slide, lx + 2.54, 2.46, 2.15, 0.42, text="Decoder-Only 因果 Transformer\nTeacher-Forcing 单次前向", font_size=7.6, color=C_SUB, align=PP_ALIGN.CENTER, line_spacing=1.22, margin=(0, 0, 0, 0))
    add_rect(slide, lx + 2.66, 2.94, 1.91, 0.30, fill=C_WHITE, border=C_NAVY_BORDER, border_pt=0.6)
    add_textbox(slide, lx + 2.66, 2.94, 1.91, 0.30, text="输入拼接：[x₁..xₙ | y₁..yₜ]", font_size=7.4, color=C_NAVY, font_name=FONT_MONO, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    add_arrow_right(slide, lx + 4.86, 2.50, 0.22, 0.16, C_RED)

    # Output frame-level READ & attention
    add_rect(slide, lx + 5.14, 1.76, 1.88, 0.72, fill=C_RED_PALE, border=C_RED, border_pt=1.0)
    add_textbox(slide, lx + 5.20, 1.83, 1.76, 0.24, text="帧级声学差异序列", font_size=8.3, bold=True, color=C_RED_DARK, align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))
    add_textbox(slide, lx + 5.20, 2.09, 1.76, 0.28, text="READₜ = −log ℓₜ", font_size=8.0, color=C_RED, font_name=FONT_MONO, align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))

    add_rect(slide, lx + 5.14, 2.66, 1.88, 0.72, fill=C_WHITE, border=C_BORDER_STRONG, border_pt=0.9)
    add_textbox(slide, lx + 5.20, 2.73, 1.76, 0.24, text="自注意力对齐矩阵", font_size=8.3, bold=True, color=C_NAVY, align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))
    add_textbox(slide, lx + 5.20, 2.99, 1.76, 0.28, text="A ∈ ℝ^{T×N} → DP π*", font_size=7.8, color=C_SUB, font_name=FONT_MONO, align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))

    # Equations card
    add_rect(slide, lx + 0.24, 3.60, lw - 0.48, 2.54, fill=C_WHITE, border=C_BORDER, border_pt=0.8)
    add_textbox(slide, lx + 0.40, 3.70, 5.5, 0.26, text="核心公式推导（论文 Eq. 1 & Eq. 2）",
                font_size=9.2, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))

    eq_blocks = [
        ("Eq. (1) 帧级条件似然", "ℓₜ(x, y) := P_θ(Yₜ = yₜ | X = x, Y_<t = y_<t)",
         "衡量在给定候选文本 x 与前序声学上下文 y_<t 条件下，真实语音 token yₜ 的生成概率。匹配对高，失配对低。"),
        ("Eq. (2) 帧级与全局声学差异", "READₜ(x, y) = −log ℓₜ ,   READ(x, y) = Σ_{t=1}^T READₜ = −log P_θ(y | x)",
         "局部错词只显著推高对应时刻 yₜ 及邻近帧的 NLL 损失，形成可定位的“尖峰警报”；累加即整句全局声学差异。"),
    ]
    for i, (lab, eq, desc) in enumerate(eq_blocks):
        ey = 4.06 + i * 1.00
        add_rect(slide, lx + 0.40, ey, lw - 0.80, 0.86, fill=C_BG_GRAY, border=C_BORDER, border_pt=0.6)
        add_rect(slide, lx + 0.40, ey, 0.055, 0.86, fill=C_RED if i == 1 else C_NAVY, border=None)
        add_textbox(slide, lx + 0.56, ey + 0.06, 2.6, 0.20, text=lab, font_size=7.9, bold=True,
                    color=C_RED_DARK if i == 1 else C_NAVY, margin=(0, 0, 0, 0))
        add_textbox(slide, lx + 0.56, ey + 0.26, lw - 1.12, 0.26, text=eq, font_size=9.0, bold=True,
                    color=C_BLACK, font_name=FONT_MONO, margin=(0, 0, 0, 0))
        add_textbox(slide, lx + 0.56, ey + 0.53, lw - 1.12, 0.28, text=desc, font_size=7.6, color=C_SUB, margin=(0, 0, 0, 0))

    # Right: 4 core advantages + Why discrete semantic AR TTS?
    rx = lx + lw + 0.24
    rw = CONTENT_W - lw - 0.24
    advs = [
        ("01", "无参考评估（Reference-Free）", "仅依赖原始语音 y，无需 GT 标注即可在任意候选假设间横向衡量相对声学质量。", C_NAVY),
        ("02", "时域局部性（Locality Modeling）", "错词引发的声学失配集中体现在对应帧区间，为细粒度定位与片段拼接奠定物理基础。", C_RED),
        ("03", "模型无关与零训练（Training-Free）", "不绑定 Whisper/NeMo/Qwen，也不在目标集微调；能力完全来自现成 TTS 内生声学知识。", C_NAVY),
        ("04", "强噪声鲁棒（Noise Robustness）", "依托 TTS 对语音声学分布的稳定建模，信噪比越低、声学误差占比越高，优势越突出。", C_RED),
    ]
    for i, (num, t, d, col) in enumerate(advs):
        ay = 1.18 + i * 1.00
        add_rect(slide, rx, ay, rw, 0.88, fill=C_WHITE, border=C_BORDER, border_pt=0.75)
        add_rect(slide, rx, ay, 0.055, 0.88, fill=col, border=None)
        add_textbox(slide, rx + 0.16, ay + 0.10, 0.42, 0.24, text=num, font_size=10.5, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, rx + 0.52, ay + 0.10, rw - 0.66, 0.24, text=t, font_size=9.2, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, rx + 0.16, ay + 0.39, rw - 0.30, 0.42, text=d, font_size=8.0, color=C_TEXT, line_spacing=1.20, margin=(0, 0, 0, 0))

    # Bottom right note: Why discrete semantic tokens?
    add_rect(slide, rx, 5.18, rw, 1.20, fill=C_RED_PALE, border=C_RED_MID, border_pt=0.8)
    add_textbox(slide, rx + 0.16, 5.29, rw - 0.32, 0.24, text="为什么选用基于语义 Token 的 AR TTS？",
                font_size=8.8, bold=True, color=C_RED_DARK, margin=(0, 0, 0, 0))
    add_textbox(slide, rx + 0.16, 5.56, rw - 0.32, 0.74,
                text="CosyVoice2 的自回归模块预测的是离散语义 Token，主要编码语言与发音内容而非背景细微噪声或无关声学纹路；因此它天然更贴近 ASR 识别正误任务，显著降低无关环境干扰。",
                font_size=8.1, color=C_TEXT, line_spacing=1.24, margin=(0, 0, 0, 0))


def build_slide_06_alignment(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="内部自注意力单调对齐让帧级异常峰精准映射回错词区间",
        subtitle="拒绝外部强制对齐器引入的跨模型失配，直接从同一 AR TTS 注意力子矩阵中用动态规划求解最优映射 π*",
        page_num=6,
        chapter_idx=1,
        viewpoint_label="核心技巧｜",
        viewpoint_text="“同源对齐 + 帧级局部峰”让 READ 不止能打分，更能像热力图一样告诉工程师“到底错在哪个词、漏在哪一秒”。",
    )

    # Left column: Eq (3) & Eq (4) + internal DP diagram
    lx, lw = MARGIN_X, 5.35
    add_rect(slide, lx, 1.18, lw, 5.20, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.8)
    add_rect(slide, lx, 1.18, lw, 0.36, fill=C_NAVY, border=None)
    add_textbox(slide, lx + 0.16, 1.18, lw - 0.32, 0.36, text="同源单调对齐：从 Speech→Text 注意力提取 π*",
                font_size=9.2, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    steps = [
        ("Step 1 · 截取因果注意力子矩阵", "拼接序列长度 T+N（N 个文本 token 在前、T 个语音 token 在后）。从全矩阵 (T+N)×(T+N) 中取出语音→文本子块 A ∈ ℝ^{T×N}，其中 A_{t,n} 表示语音帧 t 对文本词 n 的关注度。"),
        ("Step 2 · 动态规划求解单调映射（Eq. 3）", "约束 π(t+1) ≥ π(t)，边界 π(1)=1, π(T)=N：\nπ* = argmax_{π∈M} Σ_{t=1}^T A_{t, π(t)}\n确保严格单调、同源一致，零外部模型依赖。"),
        ("Step 3 · 聚合成任意文本片段差异（Eq. 4）", "READ^text_{[n₁, n₂]} = Σ_{t: n₁ ≤ π*(t) ≤ n₂} READₜ\n任意单词、短语或争议区间均可直接获得精确的声学差异得分。"),
    ]
    for i, (st, sd) in enumerate(steps):
        sy = 1.72 + i * 1.14
        add_rect(slide, lx + 0.18, sy, lw - 0.36, 0.98, fill=C_WHITE, border=C_BORDER, border_pt=0.75)
        add_rect(slide, lx + 0.18, sy, 0.055, 0.98, fill=C_RED if i == 2 else C_NAVY, border=None)
        add_textbox(slide, lx + 0.32, sy + 0.08, lw - 0.62, 0.24, text=st, font_size=8.7, bold=True,
                    color=C_RED_DARK if i == 2 else C_NAVY, margin=(0, 0, 0, 0))
        add_textbox(slide, lx + 0.32, sy + 0.34, lw - 0.62, 0.56, text=sd, font_size=7.9, color=C_TEXT,
                    line_spacing=1.24, margin=(0, 0, 0, 0))

    # Mini conceptual comparison box: External vs Internal alignment
    add_rect(slide, lx + 0.18, 5.14, lw - 0.36, 1.06, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.75)
    add_textbox(slide, lx + 0.30, 5.23, lw - 0.60, 0.22, text="为何弃用外部对齐工具（如 MFA / CTC）？",
                font_size=8.5, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    add_textbox(slide, lx + 0.30, 5.48, lw - 0.60, 0.64,
                text="• 外部对齐器来自异构声学模型，与 CosyVoice2 内部 token 边界存在系统性偏移；\n• 直接复用同一 AR TTS 的注意力头，计算零额外开销且实现语义—时间严格自洽，支撑后续段落级精炼。",
                font_size=7.9, color=C_TEXT, line_spacing=1.24, margin=(0, 0, 0, 0))

    # Right column: Original Fig 4 + detailed peak-by-peak reading guide
    rx = lx + lw + 0.24
    rw = CONTENT_W - lw - 0.24
    add_image_fit(
        slide, FIG_DIR / "fig4_case_locality.png",
        rx, 1.18, rw, 3.05,
        pad=0.08, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="图 4（论文原图）：SPGISpeech 样本上 Qwen2.5-Omni (Hyp 1) 与 Whisper medium (Hyp 2) 的 READₜ 差值曲线。",
        caption_h=0.25, caption_size=7.3,
    )

    add_rect(slide, rx, 4.35, rw, 2.03, fill=C_WHITE, border=C_BORDER, border_pt=0.8)
    add_rect(slide, rx, 4.35, rw, 0.33, fill=C_RED_PALE, border=C_RED_MID, border_pt=0.7)
    add_textbox(slide, rx + 0.16, 4.35, rw - 0.32, 0.33, text="案例逐峰解读：正负尖峰直接指认谁更忠实于语音",
                font_size=8.8, bold=True, color=C_RED_DARK, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    tb = add_textbox(slide, rx + 0.16, 4.78, rw - 0.32, 1.50, margin=(0, 0, 0, 0))
    peaks = [
        ("正向尖峰（差值 > 0）：", "Hyp 1 声学差异显著高于 Hyp 2，表明该时段 Hyp 2（Whisper medium）更受语音信号支持。", C_RED_DARK),
        ("负向尖峰（差值 < 0）：", "Hyp 2 差异显著高于 Hyp 1，表明该时段 Hyp 1（Qwen2.5-Omni）更准确贴合真实发音。", C_NAVY),
        ("典型错词精准锚定：", "曲线上的 <Del> 漏词区间与 lit / leased 替换错词在时域上激发出高幅值孤立尖峰，通过 π* 可直接回映到文本词。", C_BLACK),
        ("待解边界：", "论文坦承，当前 READ 峰主要定位“哪里错”，自动区分替换/删除/插入（S/D/I）类型仍待进一步研究。", C_SUB),
    ]
    for i, (h, b, col) in enumerate(peaks):
        add_rich_para(tb.text_frame, [("▪ ", 8.1, True, col), (h, 8.1, True, col), (b, 8.0, False, C_TEXT)],
                      first=(i == 0), line_spacing=1.22, space_after=4.5)


def build_slide_07_refinement(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="三粒度精炼机制打通从句级重排到 ROVER 融合的闭环",
        subtitle="由粗到细提供 Sentence-Level、Segment-Level 与 R+.（ROVER 集成）三种无训练假设精炼策略",
        page_num=7,
        chapter_idx=1,
        viewpoint_label="工程巧思｜",
        viewpoint_text="“争议区间 + 紧随共识区间”的分段规则配合 0.95 基座偏置，在贪心选择下仍让 >98% 的合并输出实现逐段 READ 同步下降。",
    )

    # Top: Original Fig 2 wide banner
    add_image_fit(
        slide, FIG_DIR / "fig2_segment_level.png",
        MARGIN_X, 1.16, CONTENT_W, 2.38,
        pad=0.08, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="图 2（论文原图）：Segment-level 片段级系统融合示例——识别多假设间的 DISPUTED 争议区间与 CONSENSUS 共识区间，分段取 READ 最小假设并无缝拼接。",
        caption_h=0.24, caption_size=7.4,
    )

    # Bottom: 3 strategy cards
    cw = (CONTENT_W - 0.36) / 3
    cards = [
        ("粒度 1 · 句级重打分", "Sentence-Level (Eq. 5)", C_NAVY,
         "Score(x^(i) | y) = −READ(x^(i), y)", [
             "适用：单系统 N-Best（如 Whisper Top-5）或多系统候选整句择优。",
             "原理：总声学差异越小，代表整条语音在该假设下的条件似然越高。",
             "优点：零对齐切分风险，实现最简，计算与候选数线性相关。",
             "局限：若两候选各有局部对错，整句择优无法“取长补短”。",
         ]),
        ("粒度 2 · 片段级融合", "Segment-Level (Seg.)", C_RED,
         "区间 = [争议段] + [紧随共识段]", [
             "共识定义：不仅文字内容一致，对应的语音时间跨度也必须完全相同。",
             "局部性假设：争议对自回归声学似然的影响至多延续到下一争议段开始。",
             "贪心验证：>98% 的拼接输出在每一个片段上同时实现 READ 降低。",
             "优势：极度抗噪，不依赖任何弱系统的词级投票票数。",
         ]),
        ("粒度 3 · 与 ROVER 集成", "Hybrid (R+.)", C_NAVY,
         "ROVER({Hyp₁..K} ∪ {Seg.})", [
             "痛点：不同长度片段的 READ 序列不可直接比，难在更细词级直接融合。",
             "解法：将 READ-Seg 合并句作为“新增候选”与原系统一起送入 ROVER。",
             "效应：保留 ROVER 词级投票细粒度优势，同时注入声学可靠性偏置。",
             "效果：清洁英文集全线超越纯 ROVER（如 LS-other 3.18→2.97）。",
         ]),
    ]
    for i, (t, sub, acc, formula, bullets) in enumerate(cards):
        cx = MARGIN_X + i * (cw + 0.18)
        cy = 3.68
        ch = 2.30
        add_rect(slide, cx, cy, cw, ch, fill=C_WHITE, border=C_BORDER, border_pt=0.8)
        add_rect(slide, cx, cy, cw, 0.055, fill=acc, border=None)
        add_textbox(slide, cx + 0.16, cy + 0.14, cw - 0.32, 0.26, text=t, font_size=10.2, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, cx + 0.16, cy + 0.39, cw - 0.32, 0.20, text=sub, font_size=7.6, color=acc, bold=True, margin=(0, 0, 0, 0))
        add_rect(slide, cx + 0.16, cy + 0.63, cw - 0.32, 0.30, fill=C_RED_PALE if acc == C_RED else C_NAVY_PALE,
                 border=C_RED_MID if acc == C_RED else C_NAVY_BORDER, border_pt=0.6)
        add_textbox(slide, cx + 0.20, cy + 0.63, cw - 0.40, 0.30, text=formula, font_size=7.8, bold=True,
                    color=C_RED_DARK if acc == C_RED else C_NAVY, font_name=FONT_MONO,
                    align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        tb = add_textbox(slide, cx + 0.16, cy + 1.00, cw - 0.32, 1.22, margin=(0, 0, 0, 0))
        for j, b in enumerate(bullets):
            add_rich_para(tb.text_frame, [("▸ ", 7.8, True, acc), (b, 7.8, False, C_TEXT)],
                          first=(j == 0), line_spacing=1.20, space_after=3.5)

    # Bottom mini strip: 0.95 base system prior bias
    add_rect(slide, MARGIN_X, 6.08, CONTENT_W, 0.38, fill=C_AMBER_BG, border=C_AMBER_BORDER, border_pt=0.7)
    tb = add_textbox(slide, MARGIN_X + 0.16, 6.08, CONTENT_W - 0.32, 0.38, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_rich_para(tb.text_frame, [
        ("关键工程技巧 · 基座系统偏置系数 0.95：", 8.4, True, C_AMBER_TXT),
        ("先按数据集平均 READ 选出最优基座系统，再将其 READ 序列乘以 0.95。这一轻量偏置保留了强系统的基础语言建模能力，只在声学不确定性显著时才让 READ 切换至其他候选。", 8.2, False, C_TEXT),
    ], first=True, line_spacing=1.10, space_after=0)


def build_slide_08_correlation(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="READ 与真实 WER 强相关，且噪声越重相关性越高",
        subtitle="定义 READ(hyp,y) − READ(GT,y) > 0.3 的时长占比作为类错误率指标，横跨 4 种信噪比检验度量有效性",
        page_num=8,
        chapter_idx=2,
        viewpoint_label="实证规律｜",
        viewpoint_text="相关性从清洁语音 0.7213 单调攀升至 0 dB 强噪 0.8539——这恰恰证明当错误由声学主导时，READ 的声学裁判价值最大。",
    )

    # Top full-width crisp Fig 3 scatter plot
    add_image_fit(
        slide, FIG_DIR / "fig3_scatter_corr.png",
        MARGIN_X, 1.18, CONTENT_W, 3.05,
        pad=0.06, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="图 3（论文原图）：WHAM! 加噪下不同 SNR 条件中，READ 差异超阈值（0.3）时长占比与真实 WER 的相关性散点图及回归线。",
        caption_h=0.24, caption_size=7.3,
    )

    # Bottom row: 4 correlation progression cards + right insight panel
    cards = [
        ("Clean 清洁", "0.7213", "常规干净语音下存在部分词法/拼写差异", C_NAVY),
        ("SNR = 20 dB", "0.7711", "+0.0498：轻噪下声学误差比重上升", C_NAVY),
        ("SNR = 10 dB", "0.8015", "+0.0802：突破 0.80 强相关阈值", C_RED_DARK),
        ("SNR = 0 dB", "0.8539", "+0.1326：极限噪声下高度吻合 WER", C_RED),
    ]
    cw = 1.98
    gap = 0.14
    for i, (lbl, rval, note, col) in enumerate(cards):
        cx = MARGIN_X + i * (cw + gap)
        add_rect(slide, cx, 4.42, cw, 1.96, fill=C_BG_LIGHT if i < 2 else C_RED_PALE,
                 border=C_BORDER if i < 2 else C_RED_MID, border_pt=0.8)
        add_rect(slide, cx, 4.42, cw, 0.055, fill=col, border=None)
        add_textbox(slide, cx + 0.12, 4.58, cw - 0.24, 0.24, text=lbl, font_size=8.6, bold=True, color=C_SUB, margin=(0, 0, 0, 0))
        add_textbox(slide, cx + 0.12, 4.90, cw - 0.24, 0.44, text=f"r = {rval}", font_size=16.5, bold=True, color=col, margin=(0, 0, 0, 0))
        add_rect(slide, cx + 0.12, 5.42, cw - 0.24, 0.012, fill=C_BORDER, border=None)
        add_textbox(slide, cx + 0.12, 5.54, cw - 0.24, 0.68, text=note, font_size=7.9, color=C_TEXT, line_spacing=1.22, margin=(0, 0, 0, 0))

    # Right explanation card
    rx = MARGIN_X + 4 * (cw + gap) + 0.08
    rw = CONTENT_W - (rx - MARGIN_X)
    add_rect(slide, rx, 4.42, rw, 1.96, fill=C_WHITE, border=C_NAVY_BORDER, border_pt=0.8)
    add_rect(slide, rx, 4.42, 0.06, 1.96, fill=C_NAVY, border=None)
    add_textbox(slide, rx + 0.20, 4.55, rw - 0.34, 0.26, text="深入解读：为何相关系数不是 1.0，却随噪声攀升？",
                font_size=9.1, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    tb = add_textbox(slide, rx + 0.20, 4.86, rw - 0.34, 1.40, margin=(0, 0, 0, 0))
    insights = [
        ("声学误差 vs 词法误差的天然鸿沟：", "清洁语音中很多 WER 源于标点、大小写、同音词或缩写规范差异；这些差异对发音几乎无影响，因此 READ 不将其判为高风险。"),
        ("强噪下声学主导：", "随着 SNR 从 Clean 降至 0 dB，ASR 失误越来越多来自声学听不清导致的误识/漏识，恰好落入 READ 最敏锐的检测区间。"),
        ("工程启示：", "READ 天然适合与 LM 或强语言先验模型互补——一个管声学保真，一个管词法流畅。"),
    ]
    for i, (h, b) in enumerate(insights):
        add_rich_para(tb.text_frame, [("▪ ", 8.0, True, C_RED), (h, 8.0, True, C_BLACK), (b, 7.9, False, C_TEXT)],
                      first=(i == 0), line_spacing=1.20, space_after=4)


def build_slide_09_nbest(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="N-Best 句级重打分全 8 库稳胜 Top-1，最高相对降错 21.46%",
        subtitle="基于 Whisper large-v3（beam=60 去重取 Top-5），仅凭冻结 CosyVoice2 重排即可深度释放大模型候选列表潜能",
        page_num=9,
        chapter_idx=2,
        viewpoint_label="核心数据｜",
        viewpoint_text="在混语（TALCS −20.91%）、自发对话（SWBD −20.57%）、演讲（TED3 −19.43%）和财经（SPGI −21.46%）四大真实难集上斩获 ~20% 相对降错。",
    )

    # Left: 300 DPI matplotlib chart
    add_image_fit(
        slide, FIG_DIR / "chart_nbest_rescoring.png",
        MARGIN_X, 1.18, 7.15, 4.95,
        pad=0.06, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="图：Table 1 可视化 — 上图为 Top-1 / READ / Oracle 绝对错误率，下图为 READ 相对 Top-1 降幅（%）。",
        caption_h=0.24, caption_size=7.2,
    )

    # Right: Native Table 1 + takeaways
    rx = MARGIN_X + 7.35
    rw = CONTENT_W - 7.35
    add_textbox(slide, rx, 1.18, rw, 0.26, text="表 1：N-Best 句级重打分完整实测（%）",
                font_size=9.2, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))

    headers = ["数据集", "Top-1", "READ", "相对变化", "Oracle"]
    tdata = [
        ["LS-clean", "2.06", "1.91", "−7.28%", "1.15"],
        ["LS-other", "3.66", "3.48", "−4.92%", "2.15"],
        ["VCTK-noisy", "7.41", "7.19", "−2.97%", "6.14"],
        ["ASRU-test*", "9.96", "9.67", "−2.91%", "6.20"],
        ["TALCS-test*", "18.94", "14.98", "−20.91%", "13.07"],
        ["SWBD-test", "15.02", "11.93", "−20.57%", "10.51"],
        ["TEDLIUM3", "4.22", "3.40", "−19.43%", "2.71"],
        ["SPGI-val", "4.24", "3.33", "−21.46%", "2.15"],
    ]
    tbl_sh = slide.shapes.add_table(len(tdata) + 1, 5, Inches(rx), Inches(1.48), Inches(rw), Inches(2.86))
    tbl = tbl_sh.table
    cw_t = [1.28, 0.80, 0.80, 1.16, 0.983]
    for ci, w in enumerate(cw_t):
        tbl.columns[ci].width = Inches(w)

    tbl.rows[0].height = Inches(0.34)
    for ci, h in enumerate(headers):
        style_table_cell(tbl.cell(0, ci), h, size=7.8, bold=True, color=C_WHITE, bg=C_NAVY,
                         align=PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER, border_hex="1F3A5F", pad_lr=0.03)
    for ri, row in enumerate(tdata):
        big_win = ri >= 4
        tbl.rows[ri + 1].height = Inches(0.315)
        bg = C_RED_PALE if big_win else (C_BG_LIGHT if ri % 2 == 1 else C_WHITE)
        for ci, val in enumerate(row):
            style_table_cell(
                tbl.cell(ri + 1, ci), val, size=7.8,
                bold=(ci in (0, 2, 3) and big_win) or (ci == 2),
                color=C_RED_DARK if (ci in (2, 3) and big_win) else (C_NAVY if ci == 2 else C_TEXT),
                bg=bg, align=PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER,
                border_hex="F6C8CA" if big_win else "D9D9D9", pad_lr=0.03
            )

    # Note under table (strictly clear of bottom edge: 1.48 + 2.86 = 4.34)
    add_rect(slide, rx, 4.46, rw, 1.44, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.8)
    add_textbox(slide, rx + 0.14, 4.56, rw - 0.28, 0.24, text="关键观察：为什么后 4 个难集降幅猛增 4–7 倍？",
                font_size=8.6, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    tb = add_textbox(slide, rx + 0.14, 4.82, rw - 0.28, 1.00, margin=(0, 0, 0, 0))
    obs = [
        "在 TALCS（中英混语）、SWBD（电话口语）、TED3（长演讲）、SPGI（专有名词）中，Whisper 的 Top-1 与第 2~5 候选错误率非常接近甚至倒挂（如 TALCS 2nd 18.56% < 1st 18.94%）。",
        "此时解码器内部打分难以区分孰优孰劣，而 READ 凭借真实声学似然精准捞出被埋没的更优候选。",
    ]
    for i, o in enumerate(obs):
        add_rich_para(tb.text_frame, [("▸ ", 7.8, True, C_RED), (o, 7.8, False, C_TEXT)],
                      first=(i == 0), line_spacing=1.20, space_after=4)

    add_textbox(slide, rx, 5.96, rw, 0.24, text="注：* 为中英代码切换数据集 Mixed Error Rate (MER)；其余为 WER。",
                font_size=7.1, color=C_MUTED, margin=(0, 0, 0, 0))

    # Bottom takeaway strip on left under chart? Keep clean breathing room at 6.13 -> 6.60.
    add_rect(slide, MARGIN_X, 6.20, CONTENT_W, 0.30, fill=C_BG_GRAY, border=C_BORDER, border_pt=0.6)
    add_textbox(slide, MARGIN_X + 0.14, 6.20, CONTENT_W - 0.28, 0.30,
                text="对照基线：Whisper large-v3 仍保留大量 Oracle 空间（如 SPGI-val 3.33% → 2.15%），说明更细粒度片段级融合与更强声学评分器仍有进一步下探潜力。",
                font_size=7.6, color=C_SUB, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))


def build_slide_10_syscomb_noise(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="异构融合兼顾清洁与极噪：0 dB 下全线压制单系统与 ROVER",
        subtitle="联合 Whisper large-v3 / Whisper medium / NVIDIA NeMo / Qwen2.5-Omni 四大异构架构的清洁与噪声压力测试",
        page_num=10,
        chapter_idx=2,
        viewpoint_label="核心发现｜",
        viewpoint_text="清洁场景用 R+. 兼顾词级投票与声学偏置（英文库全刷新低）；强噪或混语场景直接用 READ-Seg 规避脆弱系统对 ROVER 的投票污染。",
    )

    # Dual charts side by side
    cw_img = (CONTENT_W - 0.24) / 2
    add_image_fit(
        slide, FIG_DIR / "chart_syscomb_clean.png",
        MARGIN_X, 1.18, cw_img, 3.88,
        pad=0.05, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="左图（Table 2）：清洁场景下 R+. 在 LS-clean (1.49%) / LS-other (2.97%) / VCTK (1.52%) 创最优；READ-Seg 在混语 TALCS (8.22%) 碾压 ROVER (20.84%)。",
        caption_h=0.30, caption_size=7.1,
    )
    add_image_fit(
        slide, FIG_DIR / "chart_noisy_robustness.png",
        MARGIN_X + cw_img + 0.24, 1.18, cw_img, 3.88,
        pad=0.05, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="右图（Table 3）：0 dB 下 ROVER 全线崩盘（LS-clean 飙升至 11.53%），而 READ-Seg 8/8 击败最优单系统；SNR 越低，相对优势曲线越陡峭。",
        caption_h=0.30, caption_size=7.1,
    )

    # Bottom compact summary cards comparing key regimes
    b_y = 5.18
    b_h = 1.24
    c_w = (CONTENT_W - 0.36) / 3
    cards = [
        ("场景 A · 清洁英文（选 R+.）", C_NAVY,
         "LS-clean 1.49% | LS-other 2.97% | VCTK 1.52%",
         "四系统均较强时，ROVER 词级投票本身有效；注入 READ-Seg 候选形成 R+. 后进一步稳定压低 WER，无一例退化。"),
        ("场景 B · 混语/差距悬殊（选 READ-Seg）", C_RED,
         "TALCS: 8.22% vs 20.84% (ROVER) | ASRU: 7.27%",
         "NeMo 在 TALCS 高达 44.47%，直接拖垮 ROVER 投票；READ-Seg 凭声学差异自动隔离脆弱系统，反超最优单系统 Qwen2.5-Omni (9.21%)。"),
        ("场景 C · 0 dB 强噪声（选 READ-Seg）", C_RED_DARK,
         "LS-c: 4.87% (−28.5% vs Best) | TALCS: 30.03%",
         "SNR 20→10→0 dB 过程中，ROVER 平均误差暴涨，而 READ-Seg 凭 CosyVoice2 稳定声学先验全面守住并拓宽领先幅度。"),
    ]
    for i, (ttl, col, stat, body) in enumerate(cards):
        cx = MARGIN_X + i * (c_w + 0.18)
        add_rect(slide, cx, b_y, c_w, b_h, fill=C_WHITE if i == 0 else C_RED_PALE,
                 border=C_NAVY_BORDER if i == 0 else C_RED_MID, border_pt=0.8)
        add_rect(slide, cx, b_y, 0.055, b_h, fill=col, border=None)
        add_textbox(slide, cx + 0.15, b_y + 0.09, c_w - 0.25, 0.22, text=ttl, font_size=8.5, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, cx + 0.15, b_y + 0.33, c_w - 0.25, 0.22, text=stat, font_size=7.6, bold=True, color=C_BLACK, font_name=FONT_MONO, margin=(0, 0, 0, 0))
        add_textbox(slide, cx + 0.15, b_y + 0.58, c_w - 0.25, 0.58, text=body, font_size=7.5, color=C_TEXT, line_spacing=1.20, margin=(0, 0, 0, 0))


def build_slide_11_aispeech(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="从学术指标到工业榜首：READ 在思必驰双轨 ASR 的演化落地",
        subtitle="同一研究团队（SJTU X-LANCE × AISpeech）将论文原型直接推进至 HF Open ASR Leaderboard 第一名生产系统",
        page_num=11,
        chapter_idx=2,
        viewpoint_label="产业验证｜",
        viewpoint_text="READ 已从零训练后处理工具进化为“RL 训练奖励 + 双向贝叶斯 WCN 融合 + 三源声学参考”的工业核心引擎。",
        footer_source="来源：AISpeech/aispeech-ASR-1206-hf Model Card、aispeech-ASR-pro-1212-hf Technical Report 及 Open ASR Leaderboard (2026-12)",
    )

    # Top: Evolution flow banner (Academic -> Track 1 -> Track 2)
    bx_y = 1.24
    # Left box: Academic READ
    add_rect(slide, MARGIN_X, bx_y, 2.75, 3.65, fill=C_BG_LIGHT, border=C_BORDER_STRONG, border_pt=0.9)
    add_rect(slide, MARGIN_X, bx_y, 2.75, 0.40, fill=C_NAVY, border=None)
    add_textbox(slide, MARGIN_X + 0.12, bx_y, 2.51, 0.40, text="学术原型 · READ (2026.06)",
                font_size=9.2, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    tb = add_textbox(slide, MARGIN_X + 0.16, bx_y + 0.54, 2.43, 2.95, margin=(0, 0, 0, 0))
    for j, (h, d) in enumerate([
        ("TTS 引擎：", "冻结 CosyVoice2"),
        ("核心信号：", "单向逆向声学似然 −log P_TTS(y|x)"),
        ("用法：", "N-Best 重打分、片段级融合与 R+."),
        ("验证边界：", "零训练即插即用，0 dB 显著反超 ROVER"),
    ]):
        add_rich_para(tb.text_frame, [(h, 8.2, True, C_NAVY), (d, 8.1, False, C_TEXT)],
                      first=(j == 0), line_spacing=1.28, space_after=9)

    add_arrow_right(slide, MARGIN_X + 2.86, bx_y + 1.00, 0.30, 0.18, C_NAVY)
    add_arrow_right(slide, MARGIN_X + 2.86, bx_y + 2.50, 0.30, 0.18, C_RED)

    # Middle-Right: Two stacked industrial tracks
    tx = MARGIN_X + 3.26
    tw = CONTENT_W - 3.26

    # Track 1: 1206-hf
    add_rect(slide, tx, bx_y, tw, 1.56, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.9)
    add_rect(slide, tx, bx_y, 0.08, 1.56, fill=C_NAVY, border=None)
    add_pill(slide, tx + 0.22, bx_y + 0.16, 1.85, 0.24, "训练端落地 · RL 奖励信号", fg=C_WHITE, bg=C_NAVY, border=C_NAVY, font_size=7.0)
    add_textbox(slide, tx + 2.20, bx_y + 0.14, 5.8, 0.28, text="AISpeech/aispeech-ASR-1206-hf（2.04B · Qwen3-ASR 底座）",
                font_size=10.3, bold=True, color=C_BLACK, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_textbox(slide, tx + 0.22, bx_y + 0.52, tw - 0.42, 0.90,
                text="• 在监督微调（SFT）之后引入 GSPO 强化学习阶段，采用复合奖励函数：将传统 WER 文本奖励与 READ 声学差异奖励相结合。\n• 直接把“忠实于声音”的约束反传至端到端 Audio-LLM 参数中，无需推理期额外调用 TTS 即可内化声学接地能力。\n• 作为后续 20.39B 旗舰级联系统的核心 Stage-1 一致性锚点与 Stage-3 前向 NLL 评分主干。",
                font_size=8.2, color=C_TEXT, line_spacing=1.30, margin=(0, 0, 0, 0))

    # Track 2: pro-1212-hf
    t2y = bx_y + 1.74
    add_rect(slide, tx, t2y, tw, 1.91, fill=C_RED_PALE, border=C_RED_MID, border_pt=0.9)
    add_rect(slide, tx, t2y, 0.08, 1.91, fill=C_RED, border=None)
    add_pill(slide, tx + 0.22, t2y + 0.16, 2.20, 0.24, "推理端落地 · 双向贝叶斯升级", fg=C_WHITE, bg=C_RED, border=C_RED, font_size=7.0)
    add_textbox(slide, tx + 2.55, t2y + 0.14, 5.8, 0.28, text="AISpeech/aispeech-ASR-pro-1212-hf（20.39B · 旗舰级联系统）",
                font_size=10.3, bold=True, color=C_BLACK, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    # Two sub-modules inside Track 2
    sub_w = (tw - 0.56) / 2
    add_rect(slide, tx + 0.22, t2y + 0.52, sub_w, 1.24, fill=C_WHITE, border=C_RED_MID, border_pt=0.7)
    add_textbox(slide, tx + 0.34, t2y + 0.60, sub_w - 0.24, 0.22, text="① Quad-Paradigm Bidirectional Bayes-READ",
                font_size=8.3, bold=True, color=C_RED_DARK, margin=(0, 0, 0, 0))
    add_textbox(slide, tx + 0.34, t2y + 0.85, sub_w - 0.24, 0.84,
                text="升级 TTS 为 Fun-CosyVoice3-0.5B；在后验加权 Medoid-Pivot WCN 中融合 3 类前向异构 NLL（Audio-LLM / CTC-LLM / AED）+ 1 路逆向 READ 声学似然，将 Public-7 平均 WER 进一步压低。",
                font_size=7.7, color=C_TEXT, line_spacing=1.22, margin=(0, 0, 0, 0))

    add_rect(slide, tx + 0.34 + sub_w, t2y + 0.52, sub_w, 1.24, fill=C_WHITE, border=C_RED_MID, border_pt=0.7)
    add_textbox(slide, tx + 0.46 + sub_w, t2y + 0.60, sub_w - 0.24, 0.22, text="② 低信噪比 Tri-Token READ（SNR < 5 dB）",
                font_size=8.3, bold=True, color=C_RED_DARK, margin=(0, 0, 0, 0))
    add_textbox(slide, tx + 0.46 + sub_w, t2y + 0.85, sub_w - 0.24, 0.84,
                text="联动 TIMUSE / Dream-GSR 生成式修复作为第三声学参考流形（0.35·orig + 0.40·RE-USE + 0.25·Dream-GSR），零幻觉净降错（URGENT2024 6.26→6.24%，GigaSpeech -7 错），清洁语音 0.00s 零开销。",
                font_size=7.7, color=C_TEXT, line_spacing=1.22, margin=(0, 0, 0, 0))

    # Bottom 4-card industrial takeaway strip
    stats = [
        ("4.70%", "HF 开放权重榜首", "公开 9 集平均 WER（2026-12）", C_RED),
        ("6.89%", "盲测全榜第一", "多数据集真实盲测表现", C_NAVY),
        ("0.5B TTS", "轻量声学判别器", "Fun-CosyVoice3-0.5B 高效打分", C_RED),
        ("0.00 s", "清洁语音额外开销", "SNR < 5 dB 才触发 Tri-Token", C_NAVY),
    ]
    sw = (CONTENT_W - 0.45) / 4
    for i, (val, lab, sub, col) in enumerate(stats):
        sx = MARGIN_X + i * (sw + 0.15)
        add_rect(slide, sx, 5.18, sw, 1.18, fill=C_WHITE, border=C_BORDER, border_pt=0.8)
        add_rect(slide, sx, 5.18, sw, 0.05, fill=col, border=None)
        add_textbox(slide, sx + 0.14, 5.34, sw - 0.28, 0.36, text=val, font_size=16.5, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, sx + 0.14, 5.73, sw - 0.28, 0.24, text=lab, font_size=8.6, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, sx + 0.14, 5.98, sw - 0.28, 0.26, text=sub, font_size=7.6, color=C_SUB, margin=(0, 0, 0, 0))


def build_slide_12_roadmap(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="客观边界与三阶段落地路线图：聚焦高价值场景释放声学红利",
        subtitle="理清论文明确承认的局限性与推理算力代价，为工程团队提供可执行的分层引入建议",
        page_num=12,
        chapter_idx=2,
        viewpoint_label="总结建议｜",
        viewpoint_text="不要把 READ 当作所有流量的全量必选模块，而应优先作为“离线数据筛选 + 疑难/低 SNR 路由裁判 + RL 奖励”三把尖刀。",
    )

    # Left: 4 honest limitations
    lx, lw = MARGIN_X, 5.55
    add_rect(slide, lx, 1.18, lw, 5.20, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.8)
    add_rect(slide, lx, 1.18, lw, 0.38, fill=C_NAVY, border=None)
    add_textbox(slide, lx + 0.16, 1.18, lw - 0.32, 0.38, text="客观局限与工程边界（需提前防范）",
                font_size=9.4, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    lims = [
        ("1", "错误类型分辨力有限（S / D / I）", "READ_t 峰值能精准定位“哪里失配”，但论文明确指出其区分替换、删除、插入三种具体错误类型的能力仍有待探索。"),
        ("2", "长争议区间导致片段级退化", "当多个 ASR 系统在长段语音上连续分歧时，按“争议+共识”切分的段落会过长，segment-level 退化为 sentence-level 选择。"),
        ("3", "纯声学偏置需语言先验制衡", "READ 本质只反映 P(speech|text)，不含拼写规范与领域词法偏好；工程中必须配合 0.95 基座偏置或与前向 LLM/NLL 融合。"),
        ("4", "AR TTS Teacher-Forcing 算力开销", "每条候选假设需单独跑一遍 TTS 前向计算；在超低时延实时字幕场景不宜全量串联，更适合离线或条件触发。"),
    ]
    for i, (num, t, d) in enumerate(lims):
        ly = 1.72 + i * 1.14
        add_rect(slide, lx + 0.18, ly, lw - 0.36, 0.99, fill=C_WHITE, border=C_BORDER, border_pt=0.75)
        add_badge(slide, lx + 0.30, ly + 0.16, num, size=0.26, bg=C_RED if i in (2, 3) else C_NAVY, font_size=9.0)
        add_textbox(slide, lx + 0.66, ly + 0.14, lw - 0.96, 0.26, text=t, font_size=9.3, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, lx + 0.66, ly + 0.44, lw - 0.96, 0.46, text=d, font_size=8.0, color=C_TEXT, line_spacing=1.22, margin=(0, 0, 0, 0))

    # Right: 3-phase engineering adoption roadmap
    rx = lx + lw + 0.24
    rw = CONTENT_W - lw - 0.24
    add_rect(slide, rx, 1.18, rw, 5.20, fill=C_WHITE, border=C_BORDER, border_pt=0.8)
    add_rect(slide, rx, 1.18, rw, 0.38, fill=C_RED, border=None)
    add_textbox(slide, rx + 0.16, 1.18, rw - 0.32, 0.38, text="面向业务团队的三阶段工程落地路线图",
                font_size=9.4, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    phases = [
        ("PHASE 1 · 短期（1–2 周）", "离线数据质检与弱标注清洗", C_NAVY, [
            "利用开源 CosyVoice2 / 0.5B TTS 零训练接入现有 ASR 流水线；",
            "针对无真值线上回流音频批量计算 READ，筛除高差异低质伪标签；",
            "结合 READ_t 峰值定位难例语段，优先补标高价值长尾错误。",
        ], "预期收益：零训练成本启动声学闭环"),
        ("PHASE 2 · 中期（1–2 月）", "低信噪比 / 混语条件路由精炼", C_RED, [
            "以信噪比估计（如 SNR < 5 dB）或候选分歧度作为门控触发器；",
            "干净稳定句直通省算力；疑难句触发 N-Best / READ-Seg 或 R+.；",
            "中英混语、车载远场、电话会议等场景收益最显著（参考 -20% 级别）。",
        ], "预期收益：精度大幅跃升且平均延迟可控"),
        ("PHASE 3 · 长期（3–6 月）", "双向贝叶斯融合与 RL 奖励内化", C_NAVY, [
            "效仿 1206-hf：将 READ 作为 GSPO/GRPO 复合奖励，把声学判别力内化进端到端 ASR；",
            "效仿 pro-1212-hf：构建前向多范式 NLL + 逆向 READ 双向 WCN；",
            "与前端生成式增强（TIMUSE/Dream-GSR）解耦联动，防幻觉兜底极端噪声。",
        ], "预期收益：打造抗噪与泛化兼备的新一代 ASR 底座"),
    ]
    for i, (tag, ptitle, acc_c, bullets, kpi) in enumerate(phases):
        py = 1.72 + i * 1.54
        add_rect(slide, rx + 0.18, py, rw - 0.36, 1.38, fill=C_RED_PALE if i == 1 else C_BG_LIGHT,
                 border=C_RED_MID if i == 1 else C_BORDER, border_pt=0.8)
        add_rect(slide, rx + 0.18, py, 0.06, 1.38, fill=acc_c, border=None)
        add_pill(slide, rx + 0.34, py + 0.12, 1.78, 0.22, tag, fg=C_WHITE,
                 bg=acc_c, border=acc_c, font_size=6.8)
        add_textbox(slide, rx + 2.22, py + 0.10, rw - 2.52, 0.26, text=ptitle, font_size=9.5, bold=True,
                    color=C_BLACK, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        tb = add_textbox(slide, rx + 0.34, py + 0.40, rw - 0.66, 0.68, margin=(0, 0, 0, 0))
        for j, b in enumerate(bullets):
            add_rich_para(tb.text_frame, [("▸ ", 7.6, True, C_RED if i == 1 else C_NAVY), (b, 7.6, False, C_TEXT)],
                          first=(j == 0), line_spacing=1.18, space_after=2.2)
        add_textbox(slide, rx + 0.34, py + 1.11, rw - 0.66, 0.20, text=kpi, font_size=7.4, bold=True,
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
        build_slide_04_taxonomy,
        build_slide_05_formulation,
        build_slide_06_alignment,
        build_slide_07_refinement,
        build_slide_08_correlation,
        build_slide_09_nbest,
        build_slide_10_syscomb_noise,
        build_slide_11_aispeech,
        build_slide_12_roadmap,
    ]
    for fn in builders:
        fn(prs)

    # Confirm strictly zero speaker notes
    prs.save(str(OUT_PPTX))
    print(f"[OK] Built {OUT_PPTX} ({len(prs.slides)} slides, {OUT_PPTX.stat().st_size//1024} KB)")


if __name__ == "__main__":
    main()
