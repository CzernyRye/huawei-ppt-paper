#!/usr/bin/env python3
"""Build streamlined 12-slide native editable Huawei-style PPTX for AISpeech ASR Insight Report (NO speaker notes).

Narrative flow:
  01 全貌与榜单 (P3-P5): 基础信息与单语种边界 / 架构 / 排行榜战绩
  02 挑战与破局 (P6-P10): 四大挑战与总映射 / SURE-Tagger / READ / TIMUSE / 五阶段消融
  03 自研借鉴 (P11-P12): 五大借鉴与四大避坑红线 / ROI 矩阵与三阶段落地路线图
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
FONT_MONO = "DejaVu Sans Mono"

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)
MARGIN_X = 0.48
CONTENT_W = 13.333 - 2 * MARGIN_X  # 12.373 in
TOTAL_SLIDES = 12
FOOTER_DEFAULT = "来源：AISpeech HF Model Cards (1206/pro-1212)、TECHNICAL_REPORT、SURE-Tagger / READ / TIMUSE 论文及 Open ASR Leaderboard (2026-12)"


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


def set_cell_margins(cell, l: float = 0.05, r: float = 0.05, t: float = 0.025, b: float = 0.025) -> None:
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
                  caption_size: float = 7.1):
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
    labels = ["全貌与榜单", "挑战与破局", "自研借鉴"]
    seg_w, seg_h = 0.98, 0.30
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

    title_w = CONTENT_W - (3.04 if chapter_idx is not None else 0.0)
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
                text=footer_source, font_size=7.1, color=C_MUTED,
                valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_textbox(slide, 13.333 - MARGIN_X - 0.9, 7.15, 0.9, 0.24,
                text=f"{page_num} / {TOTAL_SLIDES}", font_size=7.8, color=C_MUTED,
                align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))


def add_badge(slide, x: float, y: float, text: str, size: float = 0.25,
              bg: RGBColor = C_RED, font_size: float = 8.6):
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


def style_table_cell(cell, text: str, size: float = 7.9, bold: bool = False,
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
    p.line_spacing = 1.10
    r = p.add_run()
    r.text = text
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.color.rgb = color
    set_east_asian_font(r, font_name)


# ---------------------------------------------------------------------------
# Slide Builders (1–12, Streamlined Engineering Insight, NO Speaker Notes)
# ---------------------------------------------------------------------------
def build_slide_01_cover(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = C_WHITE

    add_rect(slide, 0, 0, 13.333, 0.08, fill=C_RED, border=None)

    add_textbox(slide, 0.72, 1.05, 6.4, 0.30,
                text="前沿语音识别技术洞察 · 优化精简版（2026-12）",
                font_size=10.6, bold=True, color=C_RED, margin=(0, 0, 0, 0))

    tb = add_textbox(slide, 0.72, 1.48, 6.45, 2.05, margin=(0, 0, 0, 0))
    add_rich_para(tb.text_frame, [("AISpeech 思必驰 ASR", 32.5, True, C_BLACK)],
                  first=True, line_spacing=1.12, space_after=8)
    add_rich_para(tb.text_frame, [("深度洞察报告\n模型全貌 · 三篇顶会破局 · 自研借鉴", 21.5, True, C_BLACK)],
                  line_spacing=1.30, space_after=0)

    add_rect(slide, 0.72, 3.68, 1.70, 0.055, fill=C_RED, border=None)

    add_textbox(slide, 0.72, 3.92, 6.35, 0.74,
                text="剖析对象：aispeech-ASR-1206-hf (2.04B)  ×  aispeech-ASR-pro-1212-hf (20.39B)\n核心论文：SURE-Tagger (ICLR 2027) · READ (Interspeech 2026) · TIMUSE (2026-10)\n聚焦主线：基础信息与单语种边界 → 排行榜 → 挑战与破局 → 自研 ASR 借鉴",
                font_size=9.4, color=C_SUB, line_spacing=1.42, margin=(0, 0, 0, 0))

    cards = [
        ("英文单语种双轨", "1206-hf 2.04B × 1212-hf 20.39B"),
        ("开放权重 #1 · 盲测 #1", "9 集 4.70% · 盲测 6.89%"),
        ("三篇顶会闭环", "SURE-Tagger · READ · TIMUSE"),
    ]
    cw, gap = 2.04, 0.14
    for i, (k, v) in enumerate(cards):
        cx = 0.72 + i * (cw + gap)
        add_rect(slide, cx, 5.05, cw, 0.84, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.75)
        add_rect(slide, cx, 5.05, cw, 0.05, fill=C_RED if i == 1 else C_NAVY, border=None)
        add_textbox(slide, cx + 0.11, 5.19, cw - 0.22, 0.32, text=k, font_size=11.6, bold=True,
                    color=C_RED_DARK if i == 1 else C_NAVY, margin=(0, 0, 0, 0))
        add_textbox(slide, cx + 0.11, 5.53, cw - 0.22, 0.26, text=v, font_size=7.4, color=C_SUB, margin=(0, 0, 0, 0))

    add_image_fit(slide, FIG_DIR / "gen_cover_aispeech.png", 7.35, 1.15, 5.45, 4.75,
                  pad=0.06, frame_border=C_BORDER, frame_fill=C_WHITE)

    add_rect(slide, 0.72, 6.72, 11.89, 0.015, fill=C_BORDER, border=None)
    add_textbox(slide, 0.72, 6.84, 9.6, 0.28,
                text="汇报版 · 原生可编辑 PowerPoint · 12 页 · 无演讲稿（融合三篇原图与 300 DPI 自绘数据图）",
                font_size=8.0, color=C_MUTED, margin=(0, 0, 0, 0))
    add_textbox(slide, 11.0, 6.84, 1.61, 0.28, text="2026 年 12 月",
                font_size=8.0, color=C_MUTED, align=PP_ALIGN.RIGHT, margin=(0, 0, 0, 0))


def build_slide_02_overview(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="报告脉络：看全貌、拆破局、落借鉴三步穿透榜单第一",
        subtitle="剔除商业宣传，直击工程本质：它是什么模型、榜单多强、靠三篇论文解决了什么问题、我们自研怎么学",
        page_num=2,
        viewpoint_label="核心判断｜",
        viewpoint_text="思必驰登顶靠的不是单纯堆参数，而是“定向选数 → 双向声学验音 → 解耦修复防幻觉”的三篇原创论文闭环。",
    )

    add_rect(slide, MARGIN_X, 1.18, CONTENT_W, 1.16, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.85)
    add_rect(slide, MARGIN_X, 1.18, 0.075, 1.16, fill=C_NAVY, border=None)
    add_textbox(slide, MARGIN_X + 0.24, 1.29, 2.4, 0.24, text="一句话总结思必驰打法",
                font_size=9.4, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    tb = add_textbox(slide, MARGIN_X + 0.24, 1.56, CONTENT_W - 0.50, 0.68, margin=(0, 0, 0, 0))
    add_rich_para(tb.text_frame, [
        ("基于 ", 11.2, False, C_TEXT),
        ("英语单语种", 11.2, True, C_RED),
        (" 双轨体系——先用 ", 11.2, False, C_TEXT),
        ("SURE-Tagger", 11.0, True, C_NAVY),
        (" 精准选数 + ", 11.2, False, C_TEXT),
        ("READ 奖励 GSPO RL", 11.0, True, C_NAVY),
        (" 打磨 2.04B 帕累托单模型，再用三级自适应级联集成 8 模型、升级 ", 11.2, False, C_TEXT),
        ("双向 Bayes-READ", 11.0, True, C_RED),
        (" 并解耦 ", 11.2, False, C_TEXT),
        ("TIMUSE / Dream-GSR", 11.0, True, C_NAVY),
        (" 作极噪参考，最终拿下开放权重与盲测双料第一。", 11.2, False, C_TEXT),
    ], first=True, line_spacing=1.30, space_after=0)

    # 3 simplified narrative chapters
    chapters = [
        ("01", "全貌与榜单", "P3–P5", C_NAVY, [
            "基础信息与双轨规格（2.04B vs 20.39B）",
            "显式判定：实测为英语单语种（非多语种）",
            "单模型训练链与三级级联架构（8+1 模型）",
            "Open ASR Leaderboard 榜单成绩与口径核验",
        ]),
        ("02", "挑战与破局", "P6–P10", C_RED, [
            "拆解登顶路上的四大核心工程挑战",
            "SURE-Tagger：解决数据盲选漂移",
            "READ：解决前向后验盲区与强噪投票崩盘",
            "TIMUSE：解决极噪修复幻觉 + 五阶段消融",
        ]),
        ("03", "自研借鉴", "P11–P12", C_NAVY, [
            "五大可直接复用的自研 ASR 技术范式",
            "四大绝对不能照搬的合规与产品红线",
            "6 项升级举措的 ROI 四象限优先级矩阵",
            "0–6 个月分阶段交付物与验收指标路线图",
        ]),
    ]
    cw, gap = (CONTENT_W - 0.36) / 3, 0.18
    for i, (num, cname, pages, acc, items) in enumerate(chapters):
        cx = MARGIN_X + i * (cw + gap)
        add_rect(slide, cx, 2.62, cw, 2.34, fill=C_WHITE, border=C_BORDER, border_pt=0.8)
        add_rect(slide, cx, 2.62, cw, 0.06, fill=acc, border=None)
        add_textbox(slide, cx + 0.18, 2.82, 0.56, 0.38, text=num, font_size=20.0, bold=True, color=acc, margin=(0, 0, 0, 0))
        add_textbox(slide, cx + 0.72, 2.86, 2.1, 0.32, text=cname, font_size=13.5, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_pill(slide, cx + cw - 0.88, 2.88, 0.72, 0.26, pages, fg=acc,
                 bg=C_RED_PALE if acc == C_RED else C_NAVY_PALE,
                 border=C_RED_MID if acc == C_RED else C_NAVY_BORDER, font_size=7.4)
        add_rect(slide, cx + 0.18, 3.32, cw - 0.36, 0.012, fill=C_BORDER, border=None)
        tb = add_textbox(slide, cx + 0.18, 3.46, cw - 0.36, 1.38, margin=(0, 0, 0, 0))
        for j, it in enumerate(items):
            add_rich_para(tb.text_frame, [("▪  ", 8.9, True, acc), (it, 8.9, False, C_TEXT)],
                          first=(j == 0), line_spacing=1.24, space_after=5.5)

    kpis = [
        ("4.70%", "9 集综合 WER（#1）", "62 个开放权重第一 / 89 强第二", C_RED),
        ("6.89%", "盲测 Private-2 均值", "击败全部 89 强含闭源 API #1", C_NAVY),
        ("4.74% @ 290×", "2.04B 单模型帕累托", "Apache-2.0 可直接商用（H200）", C_RED),
        ("−13.2%", "URGENT24 五阶段消融", "7.19% → 6.24%（累计降 0.95 pt）", C_NAVY),
    ]
    kw = (CONTENT_W - 0.45) / 4
    for i, (val, lab, sub, col) in enumerate(kpis):
        kx = MARGIN_X + i * (kw + 0.15)
        add_rect(slide, kx, 5.24, kw, 1.08, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.75)
        add_textbox(slide, kx + 0.14, 5.36, kw - 0.28, 0.36, text=val, font_size=15.8, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, kx + 0.14, 5.75, kw - 0.28, 0.24, text=lab, font_size=8.6, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, kx + 0.14, 5.99, kw - 0.28, 0.24, text=sub, font_size=7.6, color=C_SUB, margin=(0, 0, 0, 0))


def build_slide_03_basics_language(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="基础定位：严格英语单语种双轨模型，暂不覆盖流式与多语种",
        subtitle="直接回应核心关切：单语种还是多语种？双轨版本规格差异？哪些能力已验证、哪些能力官方明确缺失？",
        page_num=3,
        chapter_idx=0,
        viewpoint_label="选型定性｜",
        viewpoint_text="公开发布的两款模型均属“离线英语短句/切片 ASR”——上游虽是多语种基座，但方法论可迁移、权重本身切勿直上中文或流式。",
    )

    # Top explicit Single-Language vs Multi-Language verdict banner
    add_rect(slide, MARGIN_X, 1.16, CONTENT_W, 1.04, fill=C_RED_PALE, border=C_RED_MID, border_pt=0.9)
    add_rect(slide, MARGIN_X, 1.16, 0.08, 1.04, fill=C_RED, border=None)
    add_pill(slide, MARGIN_X + 0.22, 1.32, 1.95, 0.30, "单语种 vs 多语种？明确判定", fg=C_WHITE, bg=C_RED, border=C_RED, font_size=7.6)
    tb = add_textbox(slide, MARGIN_X + 2.32, 1.24, CONTENT_W - 2.52, 0.88, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_rich_para(tb.text_frame, [
        ("已发布权重 = 严格英语单语种（English-Only, as measured）", 11.0, True, C_RED_DARK),
    ], first=True, line_spacing=1.18, space_after=4)
    add_rich_para(tb.text_frame, [
        ("① 官方两份 Model Card 均标注 ", 8.4, False, C_TEXT),
        ("language: en", 8.2, True, C_NAVY),
        ("，明确提示非英语默认存在退化；  ② 虽然上游 ", 8.4, False, C_TEXT),
        ("Qwen3-ASR", 8.2, True, C_NAVY),
        (" 原生支持 52 语种/方言，但 1206-hf 仅在英文集上微调与评测；  ③ ", 8.4, False, C_TEXT),
        ("三篇底层论文方法本身（SURE / READ / TIMUSE）已在中英混语与多语种上验证有效", 8.4, True, C_BLACK),
        ("——即“权重是单语种，技术路线是多语种可扩展”。", 8.4, False, C_TEXT),
    ], line_spacing=1.24, space_after=0)

    # Middle: Native dual-track spec comparison table
    add_textbox(slide, MARGIN_X, 2.34, 8.0, 0.25, text="表：双轨开源模型基础规格与工程能力全对比",
                font_size=9.3, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))

    headers = ["核心维度", "aispeech-ASR-1206-hf（单模型主力）", "aispeech-ASR-pro-1212-hf（旗舰级联集成）"]
    rows = [
        ["榜单定位", "开放权重单模型 #2 · 入选 PARETO 帕累托前沿", "开放权重系统 #1 · Private-2 盲测全榜 89 强 #1"],
        ["模型架构", "Qwen3-ASR 单体（源于 Musci-ASR-qwen-1019）", "8 常驻异构模型 + 1 可切换 LoRA（三级自适应级联）"],
        ["精确参数量 / 精度", "2.04B（2,038,052,480）· BF16 单文件 4.08 GB", "20.39B 总参 · BF16 单进程（含纯 Triton 与纯 PyTorch 封装）"],
        ["显存与硬件需求", "消费级 / 中端单卡轻松推理（transformers ≥ 5.26）", "常驻 39.01 GiB / 峰值 58.98 GiB（建议 80GB A800/H100）"],
        ["推理吞吐（RTFx）", "290× 池化（H200，batch=64，num_beams=3）", "81.63× 池化（A800，batch=256；强噪 URGENT 跌至 9.42×）"],
        ["语种与音频形态", "仅英语（en）· 短句 / 切片离线", "仅英语（en）· 短句 / 切片离线（Earnings22 按切片合通话）"],
        ["开源商用许可", "纯净 Apache-2.0（可直接商用，继承上游）", "混合协议：含 nvidia/RE-USE（NSCLv1 非商用）与 CC-BY-4.0"],
    ]
    tbl_sh = slide.shapes.add_table(len(rows) + 1, 3, Inches(MARGIN_X), Inches(2.62), Inches(CONTENT_W), Inches(2.62))
    tbl = tbl_sh.table
    col_w = [1.95, 5.10, 5.323]
    for ci, cw in enumerate(col_w):
        tbl.columns[ci].width = Inches(cw)

    tbl.rows[0].height = Inches(0.34)
    for ci, h in enumerate(headers):
        style_table_cell(tbl.cell(0, ci), h, size=8.3, bold=True, color=C_WHITE,
                         bg=C_RED_DARK if ci == 2 else C_NAVY,
                         align=PP_ALIGN.LEFT, border_hex="FFFFFF", pad_lr=0.07)
    for ri, rdata in enumerate(rows):
        tbl.rows[ri + 1].height = Inches(0.325)
        is_lic = (ri == 6)
        is_lang = (ri == 5)
        for ci, val in enumerate(rdata):
            bg = C_AMBER_BG if (is_lic and ci == 2) else (C_GREEN_BG if (is_lic and ci == 1) else (C_RED_PALE if (is_lang and ci > 0) else (C_BG_LIGHT if ri % 2 == 1 else C_WHITE)))
            fg = C_AMBER_TXT if (is_lic and ci == 2) else (C_GREEN_TXT if (is_lic and ci == 1) else (C_RED_DARK if (is_lang and ci > 0) else (C_BLACK if ci == 0 else C_TEXT)))
            style_table_cell(tbl.cell(ri + 1, ci), val, size=7.9,
                             bold=(ci == 0) or (is_lic and ci > 0) or (is_lang and ci == 0),
                             color=fg, bg=bg, align=PP_ALIGN.LEFT, pad_lr=0.07)

    # Bottom 4 explicit capability-boundary cards
    bcards = [
        ("无原生流式解码", "仅支持离线整句/批处理", "实时字幕/交互式通话需自研流式主干", C_NAVY),
        ("无时间戳与说话人分离", "仅输出规范化文本转写", "会议纪要/字幕轴需外挂 VAD+Diarization", C_NAVY),
        ("长音频靠切片处理", "无内置长篇解码/记忆机制", "Earnings22 需外部切为 341 片段再合并", C_RED),
        ("非比特级严格复现", "BF16 变长批处理微波动", "不同 batch 预计有 ~0.05 WER 点差异", C_RED),
    ]
    bw = (CONTENT_W - 0.45) / 4
    for i, (t, s, d, col) in enumerate(bcards):
        bx = MARGIN_X + i * (bw + 0.15)
        add_rect(slide, bx, 5.42, bw, 0.98, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.75)
        add_rect(slide, bx, 5.42, 0.055, 0.98, fill=col, border=None)
        add_textbox(slide, bx + 0.14, 5.52, bw - 0.24, 0.24, text=t, font_size=8.8, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, bx + 0.14, 5.79, bw - 0.24, 0.20, text=s, font_size=7.6, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, bx + 0.14, 6.02, bw - 0.24, 0.28, text=d, font_size=7.3, color=C_SUB, margin=(0, 0, 0, 0))


def build_slide_04_architecture(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="系统架构：2.04B 底座叠加三级自适应级联，协同 8 大异构模型",
        subtitle="ProAW5PlusEngine 逐句独立路由（无跨句统计、无数据集分支），兼顾干净句早退速度与强噪句多范式深修",
        page_num=4,
        chapter_idx=0,
        viewpoint_label="架构精髓｜",
        viewpoint_text="“Audio-LLM + AED + CTC-LLM + TDT + 判别增强 + 生成修复 + 逆向 TTS”七路异构各司其职，用三级门控化解精度与吞吐冲突。",
    )

    # Left: Two stacked architecture flows (1206-hf training chain + ProAW5PlusEngine cascade)
    lx, lw = MARGIN_X, 6.95

    # Top-left: 1206-hf single model pipeline
    add_rect(slide, lx, 1.18, lw, 1.24, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.8)
    add_textbox(slide, lx + 0.16, 1.25, 5.0, 0.22, text="① 单模型底座训练链路：AISpeech/aispeech-ASR-1206-hf（2.04B）",
                font_size=8.6, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    chain = [
        ("Qwen3-ASR-1.7B", "上游多语种基座"),
        ("Musci-ASR-1019", "英文微调起点"),
        ("SURE-Tagger SFT", "定向选数全参微调"),
        ("GSPO RL (READ)", "Enc全参+LM LoRA"),
        ("HF 无损权重", "707张量 · 4.08GB"),
    ]
    cw_c = 1.17
    for i, (ct, cs) in enumerate(chain):
        cx = lx + 0.16 + i * (cw_c + 0.19)
        add_rect(slide, cx, 1.56, cw_c, 0.68, fill=C_WHITE, border=C_RED if i in (2, 3) else C_NAVY_BORDER, border_pt=0.9)
        add_textbox(slide, cx + 0.04, 1.62, cw_c - 0.08, 0.26, text=ct, font_size=7.0, bold=True,
                    color=C_RED_DARK if i in (2, 3) else C_NAVY, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_textbox(slide, cx + 0.04, 1.89, cw_c - 0.08, 0.28, text=cs, font_size=6.3, color=C_SUB, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        if i < 4:
            add_arrow_right(slide, cx + cw_c + 0.03, 1.84, 0.13, 0.10, C_NAVY)

    # Bottom-left: ProAW5PlusEngine 3-stage cascade
    add_rect(slide, lx, 2.54, lw, 3.84, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.8)
    add_rect(slide, lx, 2.54, lw, 0.34, fill=C_NAVY, border=None)
    add_textbox(slide, lx + 0.16, 2.54, lw - 0.32, 0.34, text="② 旗舰集成推理架构：ProAW5PlusEngine 三级自适应级联（逐句独立）",
                font_size=8.8, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    stages = [
        ("Stage 1", "双范式快一致早退", C_NAVY,
         "1206-hf (Audio-LLM)  +  静态 KV thewhisper-large-v3-turbo (AED)",
         "归一化假设一致 → 立即退出（干净音频零额外开销，SPGI 达 149.8×）", 0.86),
        ("Stage 2", "噪声底线守卫升级", C_NAVY,
         "不一致样本 → 追加 ishiki-asr-1.0（并挂载 parakeet-tdt-0.6b-v3）",
         "2/3 同意退出；除非触发噪声守卫：dyn_db<18 dB ∧ len≥3 词 ∧ snr_tfg<10 dB", 0.86),
        ("Stage 3", "双路径增强 + 双向 Bayes-READ + Medoid-Pivot WCN", C_RED,
         "• <8 dB：RE-USE + TF-GridNetV3 判别增强多视角解码（协同 Granite-5.0-2B）\n• <5 dB：Dream-GSR native162m (Tri-Token READ 第三参考) + Audio-GER-2B-LoRA",
         "前向三范式 NLL (0.6/0.6/0.4) + 反向 CosyVoice3-0.5B READ (1.0) → WCN 融合输出", 1.24),
    ]
    sy = 3.00
    for idx, (st, sname, acc, body, foot, sh) in enumerate(stages):
        add_rect(slide, lx + 0.18, sy, lw - 0.36, sh, fill=C_RED_PALE if idx == 2 else C_WHITE,
                 border=C_RED_MID if idx == 2 else C_BORDER, border_pt=0.85)
        add_rect(slide, lx + 0.18, sy, 0.90, sh, fill=acc, border=None)
        add_textbox(slide, lx + 0.18, sy, 0.90, sh, text=st, font_size=8.8, bold=True, color=C_WHITE,
                    align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_textbox(slide, lx + 1.20, sy + 0.08, lw - 1.56, 0.24, text=sname, font_size=9.1, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, lx + 1.20, sy + 0.33, lw - 1.56, sh - 0.62, text=body, font_size=7.4, color=C_TEXT,
                    line_spacing=1.22, margin=(0, 0, 0, 0))
        add_textbox(slide, lx + 1.20, sy + sh - 0.28, lw - 1.56, 0.22, text=foot, font_size=6.9, bold=True,
                    color=C_RED_DARK if idx == 2 else C_NAVY, margin=(0, 0, 0, 0))
        sy += sh + 0.15

    # Right: Native table of 8 resident models + 1 switchable LoRA
    rx = lx + lw + 0.22
    rw = CONTENT_W - lw - 0.22
    add_textbox(slide, rx, 1.18, rw, 0.25, text="8 常驻模型 + 1 可切换 LoRA 清单（总参 20.39B）",
                font_size=8.9, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))

    mheaders = ["组件 / 模型", "范式 / 角色", "许可协议"]
    mrows = [
        ["aispeech-ASR-1206-hf", "Audio-LLM (2.04B) · S1/S3 NLL", "Apache-2.0"],
        ["thewhisper-lv3-turbo", "AED · S1 静态 KV / S3 NLL", "CC-BY-4.0"],
        ["ishiki-asr-1.0", "异构 ASR · S2/S3（+TDT 0.6B）", "CC-BY-4.0"],
        ["granite-speech-5.0-2b", "CTC-LLM · S3 解码与 NLL", "Apache-2.0"],
        ["tfgridnet_for_urgent24", "TF-GridNetV3 · 内联 SNR/增强", "CC-BY-4.0"],
        ["nvidia/RE-USE (9.61M)", "SEMamba · 纯 Triton 判别增强", "NSCLv1*"],
        ["Fun-CosyVoice3-0.5B", "AR TTS · 逆向 READ 声学打分", "Apache-2.0"],
        ["Dream-GSR native162m", "DLM+CFM · 第三参考 (<5dB)", "Apache/MIT"],
        ["Audio-GER-2B-LoRA", "158MB r=32 · 极噪纠错 (<5dB)", "Apache-2.0"],
    ]
    tbl_sh = slide.shapes.add_table(len(mrows) + 1, 3, Inches(rx), Inches(1.46), Inches(rw), Inches(4.12))
    tbl = tbl_sh.table
    tbl.columns[0].width = Inches(1.92)
    tbl.columns[1].width = Inches(2.26)
    tbl.columns[2].width = Inches(1.023)
    tbl.rows[0].height = Inches(0.35)
    for ci, h in enumerate(mheaders):
        style_table_cell(tbl.cell(0, ci), h, size=7.6, bold=True, color=C_WHITE, bg=C_NAVY,
                         align=PP_ALIGN.LEFT if ci < 2 else PP_ALIGN.CENTER, border_hex="1F3A5F", pad_lr=0.03)
    for ri, rdata in enumerate(mrows):
        tbl.rows[ri + 1].height = Inches(0.415)
        is_nscl = (ri == 5)
        is_gsr = (ri == 7)
        for ci, val in enumerate(rdata):
            bg = C_AMBER_BG if (is_nscl and ci == 2) else (C_RED_PALE if is_gsr else (C_BG_LIGHT if ri % 2 == 1 else C_WHITE))
            fg = C_AMBER_TXT if (is_nscl and ci == 2) else (C_RED_DARK if (is_gsr and ci == 0) else C_TEXT)
            style_table_cell(tbl.cell(ri + 1, ci), val, size=7.1, bold=(ci == 0) or (is_nscl and ci == 2),
                             color=fg, bg=bg, align=PP_ALIGN.LEFT if ci < 2 else PP_ALIGN.CENTER, pad_lr=0.028)

    add_rect(slide, rx, 5.72, rw, 0.66, fill=C_AMBER_BG, border=C_AMBER_BORDER, border_pt=0.7)
    add_textbox(slide, rx + 0.12, 5.78, rw - 0.24, 0.54,
                text="* 许可警示：nvidia/RE-USE 采用 NSCLv1（非商用）。自研商用部署只需替换该判别增强器为自研或 Apache/MIT 模块。",
                font_size=7.4, color=C_AMBER_TXT, bold=False, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.22, margin=(0, 0, 0, 0))


def build_slide_05_leaderboard(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="排行榜战绩：9 集 4.70% 开放权重第一，盲测 6.89% 领跑全榜",
        subtitle="Hugging Face Open ASR Leaderboard（2026-12-18）：官方公开实测与媒体披露盲测成绩口径完全闭环",
        page_num=5,
        chapter_idx=0,
        viewpoint_label="榜单核验｜",
        viewpoint_text="真正的含金量在未公开盲测集（6.89% 全榜 89 强 #1，自然对话 11.41% #1），排除刷榜嫌疑；双轨 1206/1212 口径严丝合缝。",
    )

    add_image_fit(
        slide, FIG_DIR / "chart_leaderboard_overview.png",
        MARGIN_X, 1.18, 7.65, 5.18,
        pad=0.05, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="图：左图核验 9 集综合口径 (7×4.066% + 2×6.89%)/9 = 4.694% ≈ 4.70%；右图逐集对比 1206-hf (H200) vs 1212-hf (A800)，强噪 URGENT24 直降 −25.2%。",
        caption_h=0.28, caption_size=7.0,
    )

    rx = MARGIN_X + 7.85
    rw = CONTENT_W - 7.85

    kpis = [
        ("4.70%", "开放权重 #1 / 全榜 #2", "62 个开放模型第 1（6 子集 #1），89 强第 2（5 子集前三）", C_RED),
        ("6.89%", "未公开盲测 Private-2 #1", "击败全部 89 强含闭源 API；自然对话集 11.41% 单项 #1", C_NAVY),
        ("5.30%", "2.04B 单模型 #2 · PARETO", "1206-hf 公开 7 集 4.74%@290×，VoiceCodeBench CTEM 89.88%", C_RED_DARK),
    ]
    for i, (val, lab, sub, col) in enumerate(kpis):
        ky = 1.18 + i * 0.96
        add_rect(slide, rx, ky, rw, 0.85, fill=C_RED_PALE if i == 0 else C_BG_LIGHT,
                 border=C_RED_MID if i == 0 else C_BORDER, border_pt=0.8)
        add_rect(slide, rx, ky, 0.06, 0.85, fill=col, border=None)
        add_textbox(slide, rx + 0.16, ky + 0.08, 1.35, 0.34, text=val, font_size=16.0, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, rx + 1.48, ky + 0.13, rw - 1.62, 0.24, text=lab, font_size=8.4, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, rx + 0.16, ky + 0.48, rw - 0.30, 0.28, text=sub, font_size=7.2, color=C_SUB, line_spacing=1.18, margin=(0, 0, 0, 0))

    # Extended splits compact table (1212-hf)
    add_textbox(slide, rx, 4.18, rw, 0.24, text="1212-hf 扩展评测集实测（A800-80GB）",
                font_size=8.7, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
    eh = ["评测集", "WER (%)", "RTFx"]
    er = [
        ["LibriSpeech test.clean", "0.89", "118.9×"],
        ["LibriSpeech test.other", "1.81", "67.8×"],
        ["Test-9 汇总均值", "3.463", "69.1×*"],
        ["URGENT2024-Clean", "3.74", "72.2×"],
        ["VoiceCodeBench (align)", "4.42†", "47.8×"],
    ]
    tbl_sh = slide.shapes.add_table(len(er) + 1, 3, Inches(rx), Inches(4.46), Inches(rw), Inches(1.66))
    tbl = tbl_sh.table
    tbl.columns[0].width = Inches(2.45)
    tbl.columns[1].width = Inches(1.05)
    tbl.columns[2].width = Inches(1.023)
    tbl.rows[0].height = Inches(0.28)
    for ci, h in enumerate(eh):
        style_table_cell(tbl.cell(0, ci), h, size=7.5, bold=True, color=C_WHITE, bg=C_NAVY,
                         align=PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER, border_hex="1F3A5F", pad_lr=0.04)
    for ri, row in enumerate(er):
        tbl.rows[ri + 1].height = Inches(0.276)
        hi = (ri == 2)
        for ci, val in enumerate(row):
            style_table_cell(tbl.cell(ri + 1, ci), val, size=7.5, bold=(hi or ci == 1),
                             color=C_RED_DARK if hi else C_TEXT,
                             bg=C_RED_PALE if hi else (C_BG_LIGHT if ri % 2 == 1 else C_WHITE),
                             align=PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER, pad_lr=0.04)

    add_textbox(slide, rx, 6.18, rw, 0.24, text="注：* 为宏平均 RTFx；† data_utils 标准口径为 5.48%。",
                font_size=6.9, color=C_MUTED, margin=(0, 0, 0, 0))


def build_slide_06_challenges_map(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="如何达成 4.70%？四大工程挑战与三篇顶会各司其职破局",
        subtitle="每一篇论文都精准对应一个制约真实 ASR 上限的核心短板，从数据、评估融合到极噪修复形成完整技术闭环",
        page_num=6,
        chapter_idx=1,
        viewpoint_label="核心逻辑｜",
        viewpoint_text="不要把三篇论文看作孤立发论文——它们分别守住“训练数据端、解码评估端、极噪前端”，缺任何一环都达不到 4.70% 与盲测 6.89%。",
    )

    # Left: 4 concise engineering challenges
    lx, lw = MARGIN_X, 4.65
    add_rect(slide, lx, 1.18, lw, 5.20, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.8)
    add_rect(slide, lx, 1.18, lw, 0.36, fill=C_NAVY, border=None)
    add_textbox(slide, lx + 0.16, 1.18, lw - 0.32, 0.36, text="登顶路上必须攻克的四大核心挑战",
                font_size=9.2, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    challs = [
        ("1", "数据层：属性黑盒与盲采漂移", "自由文本 Caption 存在省略歧义；整库平均 WER 掩盖“短时长+强噪”长尾崩溃，小预算随机微调反而恶化误差。", C_NAVY),
        ("2", "评估融合层：同源盲区与投票崩盘", "前向后验 P(y|x) 过度自信，纯文本 LM 不听声音；噪声或系统悬殊下 ROVER 投票会被脆弱模型直接污染。", C_RED),
        ("3", "极噪前端层：生成修复的幻觉地板", "SNR<5 dB 音素被摧毁，但把离散 token 生成式修复音频直喂 ASR 解码会引入重合成替换与幻觉。", C_NAVY),
        ("4", "系统工程层：精度与吞吐难两全", "20B 多模型全量并发推理成本过高，必须让干净句零负担通过，把重算力精准留给疑难低信噪比样本。", C_RED),
    ]
    for i, (num, t, d, col) in enumerate(challs):
        cy = 1.68 + i * 1.15
        add_rect(slide, lx + 0.16, cy, lw - 0.32, 1.01, fill=C_WHITE, border=C_BORDER, border_pt=0.75)
        add_rect(slide, lx + 0.16, cy, 0.055, 1.01, fill=col, border=None)
        add_badge(slide, lx + 0.30, cy + 0.16, num, size=0.25, bg=col, font_size=8.8)
        add_textbox(slide, lx + 0.64, cy + 0.14, lw - 0.90, 0.25, text=t, font_size=9.1, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, lx + 0.64, cy + 0.43, lw - 0.90, 0.50, text=d, font_size=7.7, color=C_TEXT, line_spacing=1.22, margin=(0, 0, 0, 0))

    # Right: Master mapping table (3 papers + cascade engineering)
    rx = lx + lw + 0.24
    rw = CONTENT_W - lw - 0.24
    add_textbox(slide, rx, 1.18, rw, 0.26, text="破局总表：三篇顶会论文与三级级联分别解决了什么问题、带来什么好处？",
                font_size=9.0, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))

    headers = ["关键技术 / 论文", "解决的核心问题", "思必驰系统落地形态", "带来的量化好处"]
    rows = [
        ["SURE-Tagger\nICLR 2027\narXiv:2610.32198",
         "挑战①\n自由描述歧义、长尾不可见、盲目选数伤底座",
         "5 层半结构化标签 + 弃权校验 → 定向筛选 1206-hf 英文 SFT 训练语料",
         "论文 η²=0.348（Caption 15.8×），1h 选数降错 14.3%；铸就 2.04B 强锚点（4.74%）"],
        ["READ\nInterspeech 2026\narXiv:2606.04680",
         "挑战②\n前向置信度失真、文本 LM 失明、强噪投票崩盘",
         "训练端：1206-hf GSPO 奖励\n推理端：CosyVoice3-0.5B 四范式双向 Bayes-READ + WCN",
         "论文 N-Best −21.46%、0dB r=0.8539；系统 Public-7 4.21%→4.08%，URGENT 7.19%→6.35%"],
        ["TIMUSE / Dream-GSR\n2026-10\narXiv:2610.34814",
         "挑战③\n极噪 (<5dB) 语音信息丢失 & 生成式增强直喂 ASR 幻觉",
         "轻量化 native162m (3.21 GiB) 严格解耦：永不直出文本，仅作 Tri-Token READ 第三参考",
         "论文 OVRL 3.225 / 控变量 12/12 全胜；系统 URGENT 6.26%→6.24%，Giga −7 错，干净集 0.00s"],
        ["ProAW5PlusEngine\n三级自适应工程\n(Triton + LoRA)",
         "挑战④\n20B 集成延迟高、依赖复杂 CUDA 编译",
         "S1 快一致早退 + S2 噪声守卫 + S3 门控；纯 Triton Mamba-1 + 158MB 可切换 LoRA",
         "池化吞吐 81.63×（SPGI 149.8× / 强噪 9.4×），全离线单进程零编译可审计"],
    ]
    tbl_sh = slide.shapes.add_table(5, 4, Inches(rx), Inches(1.48), Inches(rw), Inches(4.06))
    tbl = tbl_sh.table
    cw_t = [1.62, 1.56, 2.22, 2.083]
    for ci, w in enumerate(cw_t):
        tbl.columns[ci].width = Inches(w)

    tbl.rows[0].height = Inches(0.36)
    for ci, h in enumerate(headers):
        style_table_cell(tbl.cell(0, ci), h, size=7.9, bold=True, color=C_WHITE, bg=C_NAVY,
                         align=PP_ALIGN.LEFT, border_hex="1F3A5F", pad_lr=0.05)
    for ri, rdata in enumerate(rows):
        tbl.rows[ri + 1].height = Inches(0.925)
        bg = C_RED_PALE if ri in (1, 2) else (C_BG_LIGHT if ri == 3 else C_WHITE)
        for ci, val in enumerate(rdata):
            style_table_cell(tbl.cell(ri + 1, ci), val, size=7.5,
                             bold=(ci == 0) or (ci == 3 and ri < 3),
                             color=C_RED_DARK if (ci == 0 and ri in (1, 2)) else (C_NAVY if ci == 0 else C_TEXT),
                             bg=bg, align=PP_ALIGN.LEFT,
                             border_hex="F6C8CA" if ri in (1, 2) else "D9D9D9", pad_lr=0.05)

    # Mini flow strip underneath right table
    add_rect(slide, rx, 5.68, rw, 0.70, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.75)
    flow_nodes = ["SURE 精准选数", "READ-RL 训练底座", "双向 Bayes-READ 融合", "TIMUSE 解耦验音"]
    nw = 1.52
    for i, fn in enumerate(flow_nodes):
        nx = rx + 0.16 + i * (nw + 0.34)
        add_pill(slide, nx, 5.87, nw, 0.32, fn, fg=C_WHITE, bg=C_RED if i in (1, 2) else C_NAVY,
                 border=C_RED if i in (1, 2) else C_NAVY, font_size=7.4)
        if i < 3:
            add_arrow_right(slide, nx + nw + 0.08, 5.97, 0.18, 0.12, C_NAVY)


def build_slide_07_sure(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="破局一 · SURE-Tagger：解决盲选漂移，以 1% 精准选数锻造底座",
        subtitle="ICLR 2027 (arXiv:2610.32198v2) · 把模糊的自由文本音频描述升级为可组合查询、可拒答的 5 层结构化表征",
        page_num=7,
        chapter_idx=1,
        viewpoint_label="核心好处｜",
        viewpoint_text="与其盲目堆 10 倍低质语音时长，不如用 SURE-Tagger 精准切出短板条件并靶向补数——这是 2.04B 单模型能卡位 PARETO 前沿的根基。",
    )

    # Left: Original Fig + compact training diagram
    lx, lw = MARGIN_X, 6.75
    add_image_fit(
        slide, FIG_DIR / "fig_sure_overview.png",
        lx, 1.18, lw, 3.85,
        pad=0.06, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="图：SURE-Tagger 原论文框架 — 轻量专家模型（LID/Diarize/AED/ASR，3.91B 路由激活 1.95–3.11B）+ 语种校验 + 单次 LLM 融合生成 5 层表征。",
        caption_h=0.25, caption_size=7.1,
    )

    add_rect(slide, lx, 5.18, lw, 1.20, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.8)
    add_textbox(slide, lx + 0.16, 5.26, lw - 0.32, 0.22, text="关键论文数字对比（跨 10 库 1,000 条样本 & Qwen3-ASR-1.7B 1h 预算微调）",
                font_size=8.2, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    mini = [
        ("η² = 0.348 vs 0.022", "误差方差解释力 15.8×", C_NAVY),
        ("4.71% (−14.3%)", "1h SURE 选数 vs 基线 5.50%", C_RED),
        ("6.17% (+12.3%)", "随机采样反而大幅恶化", C_MUTED),
        ("6.83% (+24.4%)", "Captioner 选数严重漂移", C_MUTED),
    ]
    mw = (lw - 0.44) / 4
    for i, (v, l, c) in enumerate(mini):
        mx = lx + 0.14 + i * (mw + 0.055)
        add_rect(slide, mx, 5.55, mw, 0.72, fill=C_WHITE, border=C_BORDER, border_pt=0.6)
        add_textbox(slide, mx + 0.06, 5.62, mw - 0.12, 0.28, text=v, font_size=8.2, bold=True, color=c, align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))
        add_textbox(slide, mx + 0.06, 5.91, mw - 0.12, 0.28, text=l, font_size=6.5, color=C_SUB, align=PP_ALIGN.CENTER, line_spacing=1.12, margin=(0, 0, 0, 0))

    # Right: 3 structured blocks: Problem -> Method -> Benefits for AISpeech
    rx = lx + lw + 0.24
    rw = CONTENT_W - lw - 0.24
    blocks = [
        ("解决什么问题（痛点）", C_NAVY, [
            "自由文本描述“未提及 ≠ 不存在”，无法横向统计或做可靠筛选；",
            "整库平均 WER 掩盖“短时长 (<3s) + 高非语音 (≥25%)”这类 83.8% 崩溃切片；",
            "小预算下盲选或按 Caption 采样会严重偏离模型真实短板，甚至越训越差。",
        ]),
        ("核心技术做法（论文）", C_RED, [
            "5 层半结构化 Schema（L1 词法/L2 说话人/L3 时序/L4 副语言/L5 声学场景）+ 描述层共 29 轴；",
            "引入“确认存在 / 确认不存在 / 证据不足显式 null”三态语义，杜绝误标与拒答套利（null 仅 5.6%）；",
            "以跨语种一致性校验规则约束 LLM 融合，语种轴准确率由 88.90% 跃升至 98.62%。",
        ]),
        ("给思必驰带来什么好处（落地收益）", C_NAVY, [
            "直接支撑 aispeech-ASR-1206-hf Stage-1 全参 SFT 的高质量英文数据精准配比；",
            "助力 2.04B 单模型拿下 Public-7 4.74%（H200 290×）与 VoiceCodeBench CTEM 89.88%；",
            "为整个 20.39B 旗舰级联提供了最强 Stage-1 早退锚点与 Stage-3 核心前向 NLL 评分主干。",
        ]),
    ]
    bhs = [1.46, 1.88, 1.62]
    by = 1.18
    for (ttl, col, pts), bh in zip(blocks, bhs):
        add_rect(slide, rx, by, rw, bh, fill=C_RED_PALE if col == C_RED else C_WHITE,
                 border=C_RED_MID if col == C_RED else C_BORDER, border_pt=0.8)
        add_rect(slide, rx, by, 0.06, bh, fill=col, border=None)
        add_textbox(slide, rx + 0.16, by + 0.10, rw - 0.28, 0.24, text=ttl, font_size=9.5, bold=True, color=col, margin=(0, 0, 0, 0))
        add_rect(slide, rx + 0.16, by + 0.37, rw - 0.30, 0.012, fill=C_BORDER, border=None)
        tb = add_textbox(slide, rx + 0.16, by + 0.45, rw - 0.28, bh - 0.52, margin=(0, 0, 0, 0))
        for j, p in enumerate(pts):
            add_rich_para(tb.text_frame, [("▸ ", 7.9, True, col), (p, 7.9, False, C_TEXT)],
                          first=(j == 0), line_spacing=1.24, space_after=4.5)
        by += bh + 0.12


def build_slide_08_read(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="破局二 · READ：补齐逆向声学项，双端打通 RL 奖励与双向融合",
        subtitle="Interspeech 2026 (arXiv:2606.04680v2) · 把冻结 AR TTS 变为零训练、无参考、帧级可定位的声学裁判",
        page_num=8,
        chapter_idx=1,
        viewpoint_label="核心好处｜",
        viewpoint_text="训练端把声学接地直接压进 2.04B 主干（零额外推理耗时）；推理端升级四范式双向 Bayes-READ，把 Public-7 从 4.21% 压至 4.08%。",
    )

    # Left: Stacked original figures (Fig 4 locality case + Fig 2 segment combination)
    lx, lw = MARGIN_X, 6.20
    add_image_fit(
        slide, FIG_DIR / "fig_read_case.png",
        lx, 1.18, lw, 2.75,
        pad=0.06, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="图：READ 帧级局部性案例（SPGISpeech）— 正负尖峰精准锚定 <Del> 漏词与 lit / leased 错词区间。",
        caption_h=0.22, caption_size=7.0,
    )
    add_image_fit(
        slide, FIG_DIR / "fig_read_segment.png",
        lx, 4.06, lw, 2.30,
        pad=0.06, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="图：READ 片段级融合 — 按“争议区间+紧随共识区间”切分择优，>98% 合并输出同步降低 READ。",
        caption_h=0.22, caption_size=7.0,
    )

    # Right: Problem -> Method -> Dual-end benefits in AISpeech
    rx = lx + lw + 0.24
    rw = CONTENT_W - lw - 0.24

    # Problem & Paper Method
    add_rect(slide, rx, 1.18, rw, 1.98, fill=C_WHITE, border=C_BORDER, border_pt=0.8)
    add_rect(slide, rx, 1.18, 0.06, 1.98, fill=C_NAVY, border=None)
    add_textbox(slide, rx + 0.16, 1.28, rw - 0.30, 0.24, text="解决什么问题 & 核心机制",
                font_size=9.5, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    add_rect(slide, rx + 0.16, 1.56, rw - 0.32, 0.32, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.6)
    add_textbox(slide, rx + 0.20, 1.56, rw - 0.40, 0.32,
                text="READ(x, y) = −log P_TTS(y | x) = Σ −log P_θ(yₜ | x, y_<t)",
                font_size=7.8, bold=True, color=C_NAVY, font_name=FONT_MONO,
                align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    tb = add_textbox(slide, rx + 0.16, 1.96, rw - 0.30, 1.12, margin=(0, 0, 0, 0))
    for j, t in enumerate([
        "痛点：前向 ASR 后验易过度自信，纯文本 LM 不听声音；噪声或混语下 ROVER 会被弱系统拖垮（0 dB LS-clean 飙至 11.53%）。",
        "论文实证：冻结 CosyVoice2 零训练即得 N-Best 最高 −21.46% 降错；0 dB 下与 WER 相关性达 r=0.8539，8/8 库反超最优单系统与 ROVER。",
    ]):
        add_rich_para(tb.text_frame, [("▸ ", 7.9, True, C_NAVY), (t, 7.9, False, C_TEXT)],
                      first=(j == 0), line_spacing=1.24, space_after=5)

    # Dual-end industrial benefits
    add_rect(slide, rx, 3.30, rw, 2.02, fill=C_RED_PALE, border=C_RED_MID, border_pt=0.85)
    add_rect(slide, rx, 3.30, 0.06, 2.02, fill=C_RED, border=None)
    add_textbox(slide, rx + 0.16, 3.40, rw - 0.30, 0.24, text="给思必驰带来什么好处（训练端 + 推理端双落地）",
                font_size=9.5, bold=True, color=C_RED_DARK, margin=(0, 0, 0, 0))

    add_rect(slide, rx + 0.16, 3.72, rw - 0.32, 0.68, fill=C_WHITE, border=C_RED_MID, border_pt=0.65)
    add_textbox(slide, rx + 0.28, 3.78, rw - 0.56, 0.20, text="① 训练端（1206-hf）：READ 作为 GSPO 强化学习复合奖励",
                font_size=8.1, bold=True, color=C_RED_DARK, margin=(0, 0, 0, 0))
    add_textbox(slide, rx + 0.28, 4.00, rw - 0.56, 0.34,
                text="将 WER 文本奖励与 READ 声学奖励结合，直接内化进 Audio-LLM 参数——线上推理零 TTS 耗时开销。",
                font_size=7.5, color=C_TEXT, line_spacing=1.18, margin=(0, 0, 0, 0))

    add_rect(slide, rx + 0.16, 4.50, rw - 0.32, 0.70, fill=C_WHITE, border=C_RED_MID, border_pt=0.65)
    add_textbox(slide, rx + 0.28, 4.56, rw - 0.56, 0.20, text="② 推理端（pro-1212-hf）：Quad-Paradigm Bidirectional Bayes-READ",
                font_size=8.1, bold=True, color=C_RED_DARK, margin=(0, 0, 0, 0))
    add_textbox(slide, rx + 0.28, 4.78, rw - 0.56, 0.36,
                text="升级为 Fun-CosyVoice3-0.5B；融合 3 前向异构 NLL（0.6/0.6/0.4）+ 1 逆向 READ（1.0）→ 后验加权 Medoid-Pivot WCN。",
                font_size=7.5, color=C_TEXT, line_spacing=1.18, margin=(0, 0, 0, 0))

    # Bottom 3 KPI cards
    k3 = [
        ("−0.84 pt", "URGENT24 阶段降错", "7.19% → 6.35%（含增强）", C_RED),
        ("4.21% → 4.08%", "Public-7 集成均值", "显著消除同源前向盲区", C_NAVY),
        ("4.87% vs 11.53%", "论文 0 dB LS-clean", "强噪逆转 ROVER 崩溃", C_RED_DARK),
    ]
    kw = (rw - 0.22) / 3
    for i, (v, l, s, c) in enumerate(k3):
        kx = rx + i * (kw + 0.11)
        add_rect(slide, kx, 5.46, kw, 0.90, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.75)
        add_textbox(slide, kx + 0.08, 5.56, kw - 0.16, 0.28, text=v, font_size=10.6, bold=True, color=c, align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))
        add_textbox(slide, kx + 0.08, 5.87, kw - 0.16, 0.19, text=l, font_size=7.3, bold=True, color=C_BLACK, align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))
        add_textbox(slide, kx + 0.08, 6.07, kw - 0.16, 0.20, text=s, font_size=6.5, color=C_SUB, align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))


def build_slide_09_timuse(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="破局三 · TIMUSE：解耦“判别解码/生成验音”，极噪净降错零幻觉",
        subtitle="arXiv:2610.34814v1 · 文本扩散语言模型驱动的通用语音增强，思必驰用轻量解耦范式化弊为利",
        page_num=9,
        chapter_idx=1,
        viewpoint_label="核心好处｜",
        viewpoint_text="直面“生成式增强虽好听但直喂 ASR 易出幻觉”的行业陷阱，只借其修复后的谐波结构作 Tri-Token READ 参考，干净语音 0.00s 零开销。",
    )

    # Left: Original Fig 1 + paper benchmark strip
    lx, lw = MARGIN_X, 6.65
    add_image_fit(
        slide, FIG_DIR / "fig_timuse_main.png",
        lx, 1.18, lw, 3.85,
        pad=0.06, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="图：TIMUSE 原论文两阶段架构 — Dream-7B LoRA + 多层加权 Whisper 修复 S³ 语义 Token → Token-Only CFG 流匹配 + BigVGAN 24 kHz 重建。",
        caption_h=0.25, caption_size=7.0,
    )

    add_rect(slide, lx, 5.18, lw, 1.20, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.8)
    add_textbox(slide, lx + 0.16, 5.26, lw - 0.32, 0.22, text="TIMUSE 论文关键验证（URGENT 2026 & AATC 2025）",
                font_size=8.3, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    tm = [
        ("OVRL 3.225", "BAK 4.093 / NISQA 4.042 第一", C_RED),
        ("12 / 12 全胜", "控变量双基准全部指标第一", C_NAVY),
        ("80.61% vs 72.84%", "MGM 全面压制 AR 语义建模", C_RED_DARK),
        ("RTF = 0.104", "2步掩码+8步CFM (RTX 5090)", C_NAVY),
    ]
    mw = (lw - 0.44) / 4
    for i, (v, l, c) in enumerate(tm):
        mx = lx + 0.14 + i * (mw + 0.055)
        add_rect(slide, mx, 5.55, mw, 0.72, fill=C_WHITE, border=C_BORDER, border_pt=0.6)
        add_textbox(slide, mx + 0.05, 5.62, mw - 0.10, 0.28, text=v, font_size=8.2, bold=True, color=c, align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))
        add_textbox(slide, mx + 0.05, 5.91, mw - 0.10, 0.28, text=l, font_size=6.4, color=C_SUB, align=PP_ALIGN.CENTER, line_spacing=1.12, margin=(0, 0, 0, 0))

    # Right: Problem -> Decoupling Innovation -> Verified gains
    rx = lx + lw + 0.24
    rw = CONTENT_W - lw - 0.24

    add_rect(slide, rx, 1.18, rw, 1.48, fill=C_WHITE, border=C_BORDER, border_pt=0.8)
    add_rect(slide, rx, 1.18, 0.06, 1.48, fill=C_NAVY, border=None)
    add_textbox(slide, rx + 0.16, 1.28, rw - 0.28, 0.24, text="解决什么问题（极噪修复与幻觉矛盾）",
                font_size=9.3, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    add_textbox(slide, rx + 0.16, 1.58, rw - 0.28, 0.98,
                text="• 在 SNR < 5 dB 下语音谐波与音素被严重摧毁，传统判别增强能力见顶；\n• 但离散生成式修复仍受码本重合成上限约束（论文 CAcc 80.61% 仍略低于连续域 UniPASE 86.85%），直接喂给 ASR 解码容易引入替换错与流畅幻觉。",
                font_size=7.9, color=C_TEXT, line_spacing=1.26, margin=(0, 0, 0, 0))

    add_rect(slide, rx, 2.78, rw, 2.12, fill=C_RED_PALE, border=C_RED_MID, border_pt=0.85)
    add_rect(slide, rx, 2.78, 0.06, 2.12, fill=C_RED, border=None)
    add_textbox(slide, rx + 0.16, 2.88, rw - 0.28, 0.24, text="思必驰解耦创新：Dream-GSR native162m + Tri-Token READ",
                font_size=9.1, bold=True, color=C_RED_DARK, margin=(0, 0, 0, 0))
    add_rect(slide, rx + 0.16, 3.20, rw - 0.32, 0.38, fill=C_WHITE, border=C_RED_MID, border_pt=0.7)
    add_textbox(slide, rx + 0.18, 3.20, rw - 0.36, 0.38,
                text="0.35·orig + 0.40·RE-USE + 0.25·Dream-GSR",
                font_size=8.4, bold=True, color=C_RED_DARK, font_name=FONT_MONO,
                align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    tb = add_textbox(slide, rx + 0.16, 3.66, rw - 0.28, 1.16, margin=(0, 0, 0, 0))
    for j, t in enumerate([
        "轻量化：161.6M NativeAudioDLM + Whisper-lv3 enc + 9k 步微调 SenSE CFM + BigVGAN，纯 PyTorch 仅 3.21 GiB 显存。",
        "严格解耦：判别增强（RE-USE/TF-GridNetV3）供 ASR 解码；Dream-GSR 永不直出文本候选，仅在 snr_tfg<5 dB 且存在候选分歧时作第三声学参考。",
        "协同增强：联动 158 MB 可切换 Audio-GER-2B-LoRA（0.00 GiB 额外基座显存）。",
    ]):
        add_rich_para(tb.text_frame, [("▸ ", 7.6, True, C_RED), (t, 7.6, False, C_TEXT)],
                      first=(j == 0), line_spacing=1.20, space_after=3.5)

    add_rect(slide, rx, 5.02, rw, 1.34, fill=C_GREEN_BG, border=C_GREEN_TXT, border_pt=0.75)
    add_textbox(slide, rx + 0.16, 5.12, rw - 0.28, 0.22, text="给系统带来的实测好处（零幻觉净降错）",
                font_size=8.8, bold=True, color=C_GREEN_TXT, margin=(0, 0, 0, 0))
    add_textbox(slide, rx + 0.16, 5.38, rw - 0.28, 0.88,
                text="✓  URGENT2024 强噪：6.26% → 6.24%（1,161 → 1,158 错，无回归）\n✓  GigaSpeech-Cleaned：净减少 7 个词错误（−7 errors）\n✓  干净评测集（≥5 dB）：门控不触发，延迟开销严格为 0.00 s\n✓  彻底规避了生成式语音增强直喂 ASR 的“好听却乱改词”风险。",
                font_size=7.7, color=C_TEXT, line_spacing=1.26, margin=(0, 0, 0, 0))


def build_slide_10_ablation(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="系统消融与工程兑现：强噪累计降错 13.2%，零编译单进程离线审计",
        subtitle="OFFICIAL TECHNICAL_REPORT.md 逐阶段严格控变量消融（NVIDIA A800-SXM4-80GB，align_manifests 口径）",
        page_num=10,
        chapter_idx=1,
        viewpoint_label="归因结论｜",
        viewpoint_text="每一步增益都有扎实消融背书：RE-USE+READ 贡献最大降幅（−0.73 pt），双向 Bayes-READ 与 Dream-GSR 稳步榨干强噪极限余量。",
    )

    add_image_fit(
        slide, FIG_DIR / "chart_ablation_progression.png",
        MARGIN_X, 1.18, 7.65, 5.18,
        pad=0.05, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="图：左为五阶段官方消融曲线（URGENT24 强噪相对降错 13.2%）；右为各评测集自适应 RTFx，干净集早退高达 149.8×。",
        caption_h=0.25, caption_size=7.0,
    )

    rx = MARGIN_X + 7.85
    rw = CONTENT_W - 7.85
    add_textbox(slide, rx, 1.18, rw, 0.24, text="五阶段官方消融贡献归因表",
                font_size=8.9, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))

    ah = ["演进阶段", "URGENT24", "Pub-7", "关键增量"]
    ar = [
        ["Base Cascade", "7.19%", "4.21%", "多范式级联基座"],
        ["+RE-USE & READ", "6.46%", "4.09%", "−0.73 pt (最大单项)"],
        ["+Bidir Bayes-READ", "6.35%", "4.08%", "−0.11 pt (双向融合)"],
        ["+Audio-GER LoRA", "6.26%", "4.07%", "−0.09 pt (1161 错)"],
        ["+Dream-GSR Tri-Token", "6.24%", "4.066%", "−0.02 pt (Giga −7 错)"],
    ]
    tbl_sh = slide.shapes.add_table(len(ar) + 1, 4, Inches(rx), Inches(1.46), Inches(rw), Inches(2.05))
    tbl = tbl_sh.table
    for ci, w in enumerate([1.58, 0.78, 0.68, 1.483]):
        tbl.columns[ci].width = Inches(w)
    tbl.rows[0].height = Inches(0.33)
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

    # 4 crisp engineering execution highlights below table
    eng = [
        ("纯 Triton 零编译 Mamba-1", "自研 FP32 寄存器 Triton 选择性扫描核替代 mamba-ssm / causal-conv1d，strict=True 加载 nvidia/RE-USE 全部 1,416 张量。"),
        ("Dream-GSR 纯 PyTorch 封装", "无任何外部定制包依赖，仅占 3.21 GiB 显存，干净语音严格 0.00s 延迟开销。"),
        ("可切换 LoRA 零基座显存", "158 MB r=32 适配器直接挂载常驻 1206-hf 主干（disable_adapter_layers 默认关闭）。"),
        ("全离线单进程可审计验证", "已验证 HF_HUB_OFFLINE=1 单进程运行，随仓库打包 11 个评测集原始 manifest。"),
    ]
    add_textbox(slide, rx, 3.68, rw, 0.24, text="值得学习的 4 个工程落地细节",
                font_size=8.9, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    for i, (et, ed) in enumerate(eng):
        ey = 3.96 + i * 0.61
        add_rect(slide, rx, ey, rw, 0.54, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.7)
        add_rect(slide, rx, ey, 0.05, 0.54, fill=C_RED if i in (0, 1) else C_NAVY, border=None)
        tb = add_textbox(slide, rx + 0.13, ey + 0.04, rw - 0.22, 0.46, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_rich_para(tb.text_frame, [(f"{et}：", 7.4, True, C_BLACK), (ed, 7.2, False, C_TEXT)],
                      first=True, line_spacing=1.18, space_after=0)


def build_slide_11_takeaways(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="对自研 ASR 的五大核心借鉴与四大避坑红线",
        subtitle="取其方法精髓，避其部署与合规陷阱——把思必驰打法转化为适合我们自身业务与多语种场景的实战策略",
        page_num=11,
        chapter_idx=2,
        viewpoint_label="借鉴总纲｜",
        viewpoint_text="学方法论（结构化选数、READ 内化 RL、门控早退、生成解耦验音、离线大教师蒸馏），绝不照搬 59 GiB 英文重集成。",
    )

    # Left: 5 actionable takeaways
    lx, lw = MARGIN_X, 7.55
    add_rect(slide, lx, 1.18, lw, 5.20, fill=C_WHITE, border=C_BORDER, border_pt=0.8)
    add_rect(slide, lx, 1.18, lw, 0.36, fill=C_NAVY, border=None)
    add_textbox(slide, lx + 0.16, 1.18, lw - 0.32, 0.36, text="五大可直接复用的自研 ASR 技术范式（建议重点吸收）",
                font_size=9.2, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    takes = [
        ("1", "数据优先于堆参（学 SURE-Tagger）",
         "先建立多维结构化标签 + 显式 null 拒答体系，用极小诊断集定位真实长尾短板（如短音频+远场混响+口音），再按 1% 级预算定向补数，告别盲目堆清洗时长。", C_NAVY),
        ("2", "把声学裁判内化进主干模型（学 1206-hf + READ RL）",
         "不要只靠后处理堆大模型。在自研 2B 级主力底座上采用“SFT + READ 类逆向声学奖励 RL”，零额外在线推理延迟抬升单模型帕累托前沿。", C_RED),
        ("3", "在线服务用“快一致早退 + SNR 门控”（学 ProAW5PlusEngine）",
         "绝不为全部流量背负重算力。80%+ 常规清晰句用轻主干快速放行，仅在高分歧或低 SNR 疑难句上按需唤醒增强与多模型重融合。", C_NAVY),
        ("4", "强噪前端严守“判别解码 / 生成验音”解耦（学 TIMUSE 落地）",
         "任何生成式语音增强/修复模型绝不直接喂给 ASR 产出最终文本；只用判别增强做解码、用生成修复做 READ/打分参考，彻底堵死幻觉风险。", C_RED),
        ("5", "把 20B 级异构 Bayes-READ 变成“离线超级教师”",
         "线上高并发未必跑得起 59 GiB 集成，但极适合离线批跑产出近乎真值的高质量伪标签，持续蒸馏反哺自研流式与端侧小模型。", C_NAVY),
    ]
    for i, (num, t, d, col) in enumerate(takes):
        ty = 1.66 + i * 0.92
        add_rect(slide, lx + 0.16, ty, lw - 0.32, 0.82, fill=C_RED_PALE if col == C_RED else C_BG_LIGHT,
                 border=C_RED_MID if col == C_RED else C_BORDER, border_pt=0.72)
        add_badge(slide, lx + 0.28, ty + 0.27, num, size=0.27, bg=col, font_size=9.2)
        add_textbox(slide, lx + 0.66, ty + 0.09, lw - 0.96, 0.23, text=t, font_size=9.0, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, lx + 0.66, ty + 0.34, lw - 0.96, 0.42, text=d, font_size=7.6, color=C_TEXT, line_spacing=1.20, margin=(0, 0, 0, 0))

    # Right: 4 explicit red lines / pitfalls to avoid
    rx = lx + lw + 0.24
    rw = CONTENT_W - lw - 0.24
    add_rect(slide, rx, 1.18, rw, 5.20, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.8)
    add_rect(slide, rx, 1.18, rw, 0.36, fill=C_RED, border=None)
    add_textbox(slide, rx + 0.16, 1.18, rw - 0.32, 0.36, text="四大绝对不能照搬的避坑红线",
                font_size=9.2, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    redlines = [
        ("✕  语种红线", "原权重仅评测英文（English-Only）",
         "自研若覆盖中文/中英混语/方言，必须重建多语种 SURE 标签与支持中文/混语的 AR TTS READ 评估器（如 CosyVoice2/3）。"),
        ("✕  合规红线", "RE-USE 为 NSCLv1 非商用协议",
         "pro-1212-hf 不可直接用于商业产品上线；自研必须用 Apache/MIT 协议或自研判别增强前端替代 nvidia/RE-USE。"),
        ("✕  产品形态红线", "缺流式、时间戳与说话人分离",
         "原系统定位离线短句/切片评测；面向真实实时会议/车载/客服，需采用“流式主干 + 异步二遍精修”双层架构。"),
        ("✕  成本与延迟红线", "80GB 显卡常驻 39G、强噪 9.4×",
         "重集成切勿全量部署在线并发接口；应以 2B 级 Apache-2.0 单模型为主力，重级联仅限离线或高价值异步通道。"),
    ]
    for i, (tag, t, d) in enumerate(redlines):
        ry = 1.68 + i * 1.15
        add_rect(slide, rx + 0.16, ry, rw - 0.32, 1.01, fill=C_WHITE, border=C_RED_MID, border_pt=0.75)
        add_rect(slide, rx + 0.16, ry, 0.055, 1.01, fill=C_RED, border=None)
        add_pill(slide, rx + 0.30, ry + 0.11, 1.18, 0.22, tag, fg=C_RED_DARK, bg=C_RED_PALE, border=C_RED_MID, font_size=6.8)
        add_textbox(slide, rx + 1.56, ry + 0.10, rw - 1.82, 0.24, text=t, font_size=8.3, bold=True, color=C_BLACK, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_textbox(slide, rx + 0.30, ry + 0.40, rw - 0.56, 0.52, text=d, font_size=7.6, color=C_TEXT, line_spacing=1.22, margin=(0, 0, 0, 0))


def build_slide_12_roadmap(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="自研 ASR 分阶段落地路线图与投入产出（ROI）矩阵",
        subtitle="以最小工程代价撬动最大业务 WER 与强噪收益：先数据与单模型 RL 筑基，再条件路由与离线蒸馏闭环",
        page_num=12,
        chapter_idx=2,
        viewpoint_label="行动建议｜",
        viewpoint_text="第一阶段零模型重构风险即可启动（SURE 诊断选数 + READ 离线质检），用 1 个月跑通“业务短板可见 → 精准补数 → 效果验证”闭环。",
    )

    # Left: ROI quadrant chart
    add_image_fit(
        slide, FIG_DIR / "chart_self_asr_roi.png",
        MARGIN_X, 1.18, 6.45, 5.18,
        pad=0.05, frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="图：自研 ASR 六大升级举措的复杂度—收益四象限评估（标红为高 ROI 优先落地项，灰色 × 为不建议直接照搬项）。",
        caption_h=0.25, caption_size=7.0,
    )

    # Right: 3-phase execution roadmap
    rx = MARGIN_X + 6.67
    rw = CONTENT_W - 6.67
    add_rect(slide, rx, 1.18, rw, 5.18, fill=C_WHITE, border=C_BORDER, border_pt=0.8)
    add_rect(slide, rx, 1.18, rw, 0.36, fill=C_NAVY, border=None)
    add_textbox(slide, rx + 0.16, 1.18, rw - 0.32, 0.36, text="三阶段务实推进路线图（交付物 + 验收指标）",
                font_size=9.1, bold=True, color=C_WHITE, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    phases = [
        ("PHASE 1 · 0–1 月", "数据筑基与离线声学质检（高 ROI）", C_RED, [
            "交付：本地化多语种 SURE 轻标签流水线（替换闭源 LLM 融合为 7B/8B 本地模型）+ READ 离线清洗脚本（CosyVoice2/3）。",
            "动作：对业务失败集切片诊断，筛除高 READ 脏伪标，按 1%–5% 预算定向补数 SFT。",
            "验收：建立 1,000+ 条业务黄金诊断集，首轮微调在长尾崩溃子集显著降错 ≥10% rel.。",
        ]),
        ("PHASE 2 · 1–3 月", "2B 主力 RL 内化与 SNR 门控级联", C_NAVY, [
            "交付：自研 2B 单模型 SFT + GSPO（WER + READ 复合奖励）权重；上线“快一致早退 + SNR 门控”二遍精修服务。",
            "动作：替换为 Apache/MIT 合规判别增强器；高价值低 SNR 场景试点接入生成修复作 READ 第三参考流形（严禁直出文本）。",
            "验收：在线平均延迟增长 <15%，强噪/远场业务集 WER 相对下降 ≥15%，无商业许可风险。",
        ]),
        ("PHASE 3 · 3–6 月", "离线超级教师蒸馏与流式化飞轮", C_NAVY, [
            "交付：搭建离线异构 Bidirectional Bayes-READ 超级教师集群 + 业务端流式主干/异步二遍协同。",
            "动作：持续批跑线上无真值回流难例生成近真值伪标签，定期蒸馏回自研端侧/流式小模型（融合时间戳/说话人分离）。",
            "验收：形成“上线回流 → 诊断 → 教师打标 → 蒸馏迭代”的自动化数据飞轮。",
        ]),
    ]
    for i, (tag, ptitle, col, bullets) in enumerate(phases):
        py = 1.68 + i * 1.54
        add_rect(slide, rx + 0.16, py, rw - 0.32, 1.39, fill=C_RED_PALE if i == 0 else C_BG_LIGHT,
                 border=C_RED_MID if i == 0 else C_BORDER, border_pt=0.8)
        add_rect(slide, rx + 0.16, py, 0.06, 1.39, fill=col, border=None)
        add_pill(slide, rx + 0.30, py + 0.12, 1.36, 0.22, tag, fg=C_WHITE, bg=col, border=col, font_size=6.8)
        add_textbox(slide, rx + 1.76, py + 0.10, rw - 2.02, 0.26, text=ptitle, font_size=9.2, bold=True,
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
        build_slide_07_sure,
        build_slide_08_read,
        build_slide_09_timuse,
        build_slide_10_ablation,
        build_slide_11_takeaways,
        build_slide_12_roadmap,
    ]
    for fn in builders:
        fn(prs)

    prs.save(str(OUT_PPTX))
    print(f"[OK] Built {OUT_PPTX} ({len(prs.slides)} slides, {OUT_PPTX.stat().st_size//1024} KB)")


if __name__ == "__main__":
    main()
