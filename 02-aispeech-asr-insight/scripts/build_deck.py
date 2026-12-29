#!/usr/bin/env python3
"""Build a 12-slide native editable Huawei-style PPTX for AISpeech ASR Insight Report (NO speaker notes)."""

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

FONT_CN = "Noto Sans CJK SC"
FONT_MONO = "DejaVu Sans Mono"

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)
MARGIN_X = 0.48
CONTENT_W = 13.333 - 2 * MARGIN_X  # 12.373 in
TOTAL_SLIDES = 12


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
                  caption_h: float = 0.21,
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
    labels = ["洞察分析", "技术架构", "实证与产业"]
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
                     footer_source: str = "来源：AISpeech HF Model Cards、SURE-Tagger / READ / TIMUSE 论文、Open ASR Leaderboard 及新浪财经/极客公园（2026-12）") -> None:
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
        text=subtitle, font_size=9.3, color=C_SUB,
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
            [(viewpoint_label, 9.8, True, C_RED), (viewpoint_text, 9.5, False, C_BLACK)],
            first=True, line_spacing=1.12, space_after=0
        )

    add_textbox(slide, MARGIN_X, 7.15, CONTENT_W - 1.0, 0.24,
                text=footer_source, font_size=7.2, color=C_MUTED,
                valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_textbox(slide, 13.333 - MARGIN_X - 0.9, 7.15, 0.9, 0.24,
                text=f"{page_num} / {TOTAL_SLIDES}", font_size=7.8, color=C_MUTED,
                align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))


def add_badge(slide, x: float, y: float, text: str, size: float = 0.24,
              bg: RGBColor = C_RED, font_size: float = 8.5):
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
             border: RGBColor = C_RED_MID, font_size: float = 7.8):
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


# ---------------------------------------------------------------------------
# Slide Builders (1–12, NO Speaker Notes)
# ---------------------------------------------------------------------------
def build_slide_01_cover(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = C_WHITE

    add_rect(slide, 0, 0, 13.333, 0.08, fill=C_RED, border=None)

    add_textbox(slide, 0.72, 1.05, 6.4, 0.30,
                text="语音大模型竞争格局与工程系统拆解 · 2026 年 12 月",
                font_size=10.8, bold=True, color=C_RED, margin=(0, 0, 0, 0))

    tb = add_textbox(slide, 0.72, 1.48, 6.55, 2.05, margin=(0, 0, 0, 0))
    add_rich_para(tb.text_frame, [("AISpeech 思必驰 ASR", 33.0, True, C_BLACK)],
                  first=True, line_spacing=1.12, space_after=8)
    add_rich_para(tb.text_frame, [("完整洞察报告\n从三篇顶会原创到登顶开放权重榜首", 22.0, True, C_BLACK)],
                  line_spacing=1.28, space_after=0)

    add_rect(slide, 0.72, 3.68, 1.70, 0.055, fill=C_RED, border=None)

    add_textbox(slide, 0.72, 3.90, 6.45, 0.68,
                text="双轨系统拆解：aispeech-ASR-1206-hf (2.04B)  ×  aispeech-ASR-pro-1212-hf (20.39B)\n核心技术底座：SURE-Tagger (ICLR 2027) · READ (Interspeech 2026) · TIMUSE (2026)",
                font_size=10.2, color=C_SUB, line_spacing=1.40, margin=(0, 0, 0, 0))

    cards = [
        ("开放权重 #1 / 盲测全榜 #1", "9集 4.70% · 盲测 6.89%"),
        ("三篇顶会方法闭环", "选数 → 双向验音 → 解耦修复"),
        ("双轨开源与三大垂域", "2.04B PARETO · 3000万车端"),
    ]
    cw, ch, gap = 2.08, 0.88, 0.15
    for i, (ct, cd) in enumerate(cards):
        cx = 0.72 + i * (cw + gap)
        add_rect(slide, cx, 4.94, cw, ch, fill=C_BG_LIGHT, border=C_BORDER_STRONG, border_pt=0.75)
        add_rect(slide, cx, 4.94, cw, 0.045, fill=C_RED if i == 0 else C_NAVY, border=None)
        add_textbox(slide, cx + 0.12, 5.10, cw - 0.22, 0.30,
                    text=ct, font_size=9.5, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, cx + 0.12, 5.42, cw - 0.22, 0.30,
                    text=cd, font_size=8.3, color=C_SUB, margin=(0, 0, 0, 0))

    add_image_fit(slide, FIG_DIR / "gen_cover_aispeech.png",
                  x=7.38, y=1.35, w=5.42, h=4.35, pad=0.04,
                  frame_border=None, frame_fill=C_WHITE)

    add_rect(slide, 0.72, 6.46, 11.89, 0.014, fill=C_BORDER, border=None)
    add_textbox(slide, 0.72, 6.60, 10.2, 0.36,
                text="核心信源：Hugging Face Model Cards · Open ASR Leaderboard (2026-12-18) · arXiv 论文 · 新浪财经 / 极客公园  |  日期：2026年12月29日",
                font_size=8.8, color=C_SUB, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_textbox(slide, 11.2, 6.60, 1.4, 0.36,
                text="汇报版 · 12 页", font_size=8.8, color=C_MUTED,
                align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))


def build_slide_02_agenda(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="以“学术原始创新 → 系统级工程集成 → 三大垂域商业闭环”透视思必驰 ASR 核心竞争力",
        subtitle="全篇目录与分析主线：用 8 项一手信源完整还原登顶榜首的技术密码、工程实现、商业版图与客观边界",
        page_num=2,
    )

    parts = [
        ("01", "洞察分析", "P3 – P4", C_NAVY, "为何能击败 62 个开放权重与 89 强盲测？",
         [("P3 榜单登顶与口径透视", "对齐 Public-7 / Private-2 / Full-9 三大口径，验证 4.70% 与 4.07% 完全闭环"),
          ("P4 组织底座与产学研机制", "剖析思必驰“模芯云用”+ 上交大 X-LANCE 联合实验室如何缩短顶会转化链路")],
         "输出：确认登顶含金量与可复制的研发组织优势"),
        ("02", "技术架构", "P5 – P9", C_RED, "双轨系统与三篇顶会如何严密咬合？",
         [("P5 双轨矩阵", "2.04B Apache-2.0 单模型卡位帕累托前沿 vs 20.39B 旗舰级联冲极限"),
          ("P6 级联总图", "ProAW5PlusEngine 三级门控编排 8 大异构模型 + 1 可切换 LoRA"),
          ("P7 SURE-Tagger", "结构化靶向选数 + GSPO(WER+READ) 强化学习锻造 1206-hf"),
          ("P8 READ 验音", "反向 TTS 声学差异打分，升级四范式双向 Bayes-READ + WCN"),
          ("P9 TIMUSE 解耦", "162M 掩码语义修复仅作第三声学参考流形，彻底规避生成幻觉")],
         "输出：掌握每一层精度增益背后的核心机制"),
        ("03", "实证与产业", "P10 – P12", C_NAVY, "工程兑现度如何？边界与借鉴路径是什么？",
         [("P10 消融与工程", "5 阶段消融 URGENT24 −13.2%，零编译 Triton + 离线 11 集可审计"),
          ("P11 商业落地", "智慧出行（3000万车）、智慧办公（1000+政企）、智慧物联（50+品类）"),
          ("P12 边界与借鉴", "直面 NSCLv1 许可、39–59G 显存、非流式等 5 边界及 4 步落地路径")],
         "输出：形成面向自身业务的可执行 ASR 升级策略"),
    ]
    pw, gap, py, ph = 3.96, 0.245, 1.24, 3.62
    for i, (num, title, prange, accent, q, items, foot) in enumerate(parts):
        px = MARGIN_X + i * (pw + gap)
        add_rect(slide, px, py, pw, ph, fill=C_WHITE, border=C_BORDER_STRONG, border_pt=0.8)
        add_rect(slide, px, py, pw, 0.06, fill=accent, border=None)
        add_textbox(slide, px + 0.18, py + 0.15, 0.62, 0.40,
                    text=num, font_size=21, bold=True, color=accent, margin=(0, 0, 0, 0))
        add_textbox(slide, px + 0.74, py + 0.18, 2.0, 0.34,
                    text=title, font_size=14.8, bold=True, color=C_BLACK, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_pill(slide, px + pw - 0.96, py + 0.22, 0.78, 0.25, prange,
                 fg=accent, bg=C_RED_PALE if accent == C_RED else C_NAVY_PALE,
                 border=C_RED_MID if accent == C_RED else C_NAVY_BORDER, font_size=8.2)
        add_textbox(slide, px + 0.18, py + 0.60, pw - 0.36, 0.28,
                    text=q, font_size=9.4, bold=True, color=C_SUB, margin=(0, 0, 0, 0))
        add_rect(slide, px + 0.18, py + 0.92, pw - 0.36, 0.012, fill=C_BORDER, border=None)

        tb = add_textbox(slide, px + 0.18, py + 1.02, pw - 0.34, 2.06, margin=(0, 0, 0, 0))
        for j, (k, v) in enumerate(items):
            add_rich_para(tb.text_frame,
                          [("▪ ", 8.8, True, accent), (f"{k}：", 8.8, True, C_BLACK), (v, 8.4, False, C_TEXT)],
                          first=(j == 0), line_spacing=1.20, space_after=4.5)

        add_rect(slide, px + 0.14, py + ph - 0.44, pw - 0.28, 0.32, fill=C_BG_GRAY, border=None)
        add_textbox(slide, px + 0.22, py + ph - 0.44, pw - 0.40, 0.32,
                    text=foot, font_size=8.0, bold=True, color=accent, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    # Bottom 5-node native value chain
    add_textbox(slide, MARGIN_X, 5.14, CONTENT_W, 0.28,
                text="思必驰 ASR 全链路价值闭环：从数据治理到极强噪验音的系统级壁垒",
                font_size=10.6, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))

    nodes = [
        ("1", "靶向数据筛选", "SURE-Tagger (ICLR'27)\n半结构化属性选数", C_NAVY_PALE, C_NAVY_BORDER, C_NAVY),
        ("2", "后训练底座锻造", "SFT + GSPO 强化学习\n2.04B 1206-hf (4.74%)", C_NAVY_PALE, C_NAVY_BORDER, C_NAVY),
        ("3", "三级异构级联", "8 常驻模型 + 1 LoRA\n动态 SNR 路由 81.6×", C_RED_PALE, C_RED_MID, C_RED),
        ("4", "双向验音 + 解耦修复", "READ (IS'26) + TIMUSE\nURGENT24 −25.2% rel.", C_RED_PALE, C_RED_MID, C_RED),
        ("5", "垂域规模化反哺", "出行/办公/物联场景数据\n回流驱动下一代模型", C_WHITE, C_RED, C_RED),
    ]
    bw, bh, agap = 2.24, 1.06, 0.293
    by = 5.52
    for i, (idx, st, sd, bfill, bborder, acc) in enumerate(nodes):
        bx = MARGIN_X + i * (bw + agap)
        add_rect(slide, bx, by, bw, bh, fill=bfill, border=bborder, border_pt=1.3 if i == 4 else 0.8, rounded=True)
        add_badge(slide, bx + 0.14, by + 0.14, idx, size=0.24, bg=acc, font_size=8.4)
        add_textbox(slide, bx + 0.44, by + 0.11, bw - 0.56, 0.28,
                    text=st, font_size=9.7, bold=True, color=C_RED if i == 4 else C_BLACK,
                    valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_textbox(slide, bx + 0.14, by + 0.46, bw - 0.26, 0.50,
                    text=sd, font_size=8.3, color=C_SUB, line_spacing=1.22, margin=(0, 0, 0, 0))
        if i < 4:
            add_arrow_right(slide, bx + bw + 0.046, by + bh / 2 - 0.07, w=0.20, h=0.14, color=acc)


def build_slide_03_leaderboard(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="登顶背后：以 4.70% 斩获开放权重榜首，更在未公开测试集以 6.89% 击败全榜 89 强",
        subtitle="Hugging Face Open ASR Leaderboard（2026-12-18 榜单）：系统公开集、盲测集与媒体报道口径精确对齐",
        page_num=3,
        chapter_idx=0,
        viewpoint_label="核心判断：",
        viewpoint_text="真正的含金量不在公开集刷榜，而在未公开盲测集（6.89%）与高难自然对话（11.41%）同时击败闭源 API 登顶全榜第一，验证了强泛化硬实力。",
    )

    lx, lw = MARGIN_X, 7.68
    add_image_fit(
        slide, FIG_DIR / "chart_leaderboard_overview.png",
        x=lx, y=1.18, w=lw, h=4.48, pad=0.04,
        frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="注：1212-hf Public-7 为官方 A800-80GB 实测，1206-hf Public-7 为官方 HF Jobs H200 实测；9 集与盲测排名引自新浪财经/极客公园 2026-12 报道。"
    )

    # Bottom dataset scope ribbon
    add_rect(slide, lx, 5.74, lw, 0.72, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.75)
    add_rect(slide, lx, 5.74, 0.055, 0.72, fill=C_NAVY, border=None)
    tbd = add_textbox(slide, lx + 0.16, 5.79, lw - 0.28, 0.62, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_rich_para(
        tbd.text_frame,
        [("榜单 9 集构成核验（hf-audio/open_asr_leaderboard v1.21.0）：", 8.4, True, C_NAVY),
         ("AMI-Cleaned（会议）、Earnings22-AA（财经通话）、GigaSpeech-Cleaned（播客/YouTube）、SPGISpeech（金融会议）、URGENT24（强噪混响）、Voice Arena Monsoon（印度口音对话）、VoxPopuli-AA（议会演讲）+ Private scripted & conversational（2 个未公开盲测集）。", 7.8, False, C_TEXT)],
        first=True, line_spacing=1.22, space_after=0
    )

    # Right 4 KPI Cards
    rx, rw = lx + lw + 0.26, CONTENT_W - lw - 0.26  # 4.433 in
    kpis = [
        ("4.70%", "开放权重榜 #1 / 全榜 #2", C_RED,
         "aispeech-ASR-pro-1212-hf 在 62 个开放权重模型/系统中综合第 1（6 项子集第 1）；纳入闭源 API 共 89 强中排名第 2（5 项全榜前三）。"),
        ("6.89%", "未公开盲测集（Private）全榜 #1", C_RED,
         "最能检验真实泛化的 2 个未公开集平均 6.89% 力压全部闭源 API；高难度未公开自然对话集 11.41% 同摘全榜单项第 1。"),
        ("5.30%", "单模型 #2 · 入选 PARETO 前沿", C_NAVY,
         "同期非集成单模型 aispeech-ASR-1206-hf（2.04B）在全部开放权重单模型中排名第 2，凭极小参数量跻身精度—规模帕累托前沿。"),
        ("口径闭环", "为何报告写 4.07%，新闻写 4.70%？", C_NAVY,
         "报告 4.066% 是 7 个公开默认集均值；新闻 4.70% = (7×4.066 + 2×6.89) ÷ 9 = 4.694%。两者并非冲突，而是完整交叉印证。"),
    ]
    ky, kh, kgap = 1.18, 1.21, 0.14
    for num, head, col, desc in kpis:
        add_rect(slide, rx, ky, rw, kh, fill=C_WHITE, border=C_BORDER_STRONG, border_pt=0.75)
        add_rect(slide, rx, ky, 0.06, kh, fill=col, border=None)
        add_textbox(slide, rx + 0.16, ky + 0.10, 1.25, 0.36,
                    text=num, font_size=15.0 if len(num) <= 5 else 11.5, bold=True, color=col,
                    valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_textbox(slide, rx + 1.38, ky + 0.10, rw - 1.50, 0.36,
                    text=head, font_size=8.9, bold=True, color=C_BLACK,
                    valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_rect(slide, rx + 0.16, ky + 0.49, rw - 0.30, 0.01, fill=C_BORDER, border=None)
        add_textbox(slide, rx + 0.16, ky + 0.54, rw - 0.28, 0.60,
                    text=desc, font_size=7.9, color=C_TEXT, line_spacing=1.20, margin=(0, 0, 0, 0))
        ky += kh + kgap


def build_slide_04_org_rnd(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="组织底座：“模芯云用”全栈产业平台联动 X-LANCE 实验室，打通顶会算法到系统短链",
        subtitle="研发与开源策略洞察：并非孤立的竞赛刷分，而是系统级对话 AI 企业长期产学研协同的集中兑现",
        page_num=4,
        chapter_idx=0,
        viewpoint_label="核心判断：",
        viewpoint_text="多数团队止步于单篇论文刷 SOTA，思必驰的壁垒在于把“数据筛选、反向验音、生成修复”三项顶会原创无缝装配为单进程可复现系统。",
    )

    # Left 46%: Native 3-layer R&D ecosystem diagram
    lx, lw = MARGIN_X, 5.50
    add_textbox(slide, lx, 1.15, lw, 0.25,
                text="思必驰产学研协同研发底座（HF 组织页与公开报道）",
                font_size=9.9, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))

    layers = [
        ("顶层 · 学术原始创新源", C_NAVY, C_NAVY_PALE,
         [("AISpeech–SJTU Joint R&D Center", "联合上海交通大学 X-LANCE Lab（Kai Yu 团队）"),
          ("江苏省语言计算及应用重点实验室", "思必驰牵头，联合上海交大、苏州大学共建")]),
        ("中层 · 六大自研核心技术体系", C_RED, C_RED_PALE,
         [("听觉感知 · 语言认知 · 多模态交互", "涵盖前端拾音降噪、识别理解、双向验音"),
          ("大模型/智能体 · 芯片端侧 · 柔性定制", "“模·芯·云·用”全栈自研，端云一体协同")]),
        ("底层 · 产业平台与标准话语权", C_NAVY, C_BG_LIGHT,
         [("国家语言计算开放创新平台", "剑桥 2007 创立 · 苏州 2008 总部 · 专精特新“小巨人”"),
          ("ITU 车载语音交互国际标准", "中国企业主导发起的首个车载语音国际标准")]),
    ]
    ly = 1.48
    for ltitle, col, bg, cards in layers:
        add_rect(slide, lx, ly, lw, 1.38, fill=bg, border=C_BORDER_STRONG, border_pt=0.75)
        add_rect(slide, lx, ly, lw, 0.30, fill=col, border=None)
        add_textbox(slide, lx + 0.14, ly, lw - 0.28, 0.30,
                    text=ltitle, font_size=9.0, bold=True, color=C_WHITE,
                    valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        cw = (lw - 0.42) / 2
        for j, (ct, cd) in enumerate(cards):
            cx = lx + 0.14 + j * (cw + 0.14)
            add_rect(slide, cx, ly + 0.42, cw, 0.84, fill=C_WHITE, border=C_BORDER, border_pt=0.65)
            add_textbox(slide, cx + 0.11, ly + 0.50, cw - 0.20, 0.34,
                        text=ct, font_size=8.4, bold=True, color=C_BLACK,
                        line_spacing=1.15, margin=(0, 0, 0, 0))
            add_textbox(slide, cx + 0.11, ly + 0.86, cw - 0.20, 0.34,
                        text=cd, font_size=7.6, color=C_SUB, line_spacing=1.16, margin=(0, 0, 0, 0))
        ly += 1.56
        if ly < 5.9:
            add_arrow_down(slide, lx + lw / 2 - 0.08, ly - 0.18, w=0.16, h=0.15, color=col)

    # Timeline footer under diagram
    add_rect(slide, lx, 6.08, lw, 0.38, fill=C_BG_GRAY, border=C_BORDER, border_pt=0.65)
    add_textbox(slide, lx + 0.12, 6.08, lw - 0.24, 0.38,
                text="2026年10月开源三篇论文  →  12月开源 1206/1212 双轨模型  →  12月18日登顶 HF 开放权重榜首",
                font_size=7.8, bold=True, color=C_RED_DARK, align=PP_ALIGN.CENTER,
                valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    # Right 52%: 4x4 Research-to-System Matrix
    rx, rw = lx + lw + 0.28, CONTENT_W - lw - 0.28  # 6.593 in
    add_textbox(slide, rx, 1.15, rw, 0.25,
                text="学术原创 → 系统工程落地映射矩阵（全链路可追溯）",
                font_size=9.9, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))

    headers = ["核心支柱 / 学术出处", "解决的科学问题", "系统实现角色", "核心量化收益"]
    rows = [
        ["SURE-Tagger\nICLR 2027\narXiv:2610.32198", "自由描述覆盖不一、\n“未提≠没有”、盲采导致\n强基座微调负迁移", "筛选 1206-hf 英文 SFT\n高质量语料；支撑 Stage-1\n快一致与底座锚点", "1h 微调 Qwen3-ASR\n降错 14.3%；支撑\n1206 达到 4.74%"],
        ["READ\nInterspeech 2026\narXiv:2606.04680", "传统前向后验与纯文本\nLM 在噪声/口音/同音词\n下存在判别同源盲区", "① 1206-hf GSPO 奖励信号\n② 1212-hf 四范式双向\nBayes-READ (CosyVoice3)", "Public-7 4.21%→4.08%\nURGENT24 6.46%→6.35%\nN-Best 最高降 21.46%"],
        ["TIMUSE / Dream-GSR\n2026 预印本\narXiv:2610.34814", "极强噪(<5dB)下离散重\n合成波形直输 ASR 会引\n入替换与幻觉伪影", "解耦为 Tri-Token READ\n第三声学参考流形，绝不\n直出 ASR 候选文本", "URGENT24 6.26%→6.24%\nGigaSpeech −7 词错\n干净集 0.00s 额外开销"],
        ["开放可审计工程\nHF Model Cards +\neval_results", "榜单分数难以复现、\n依赖复杂编译及暗箱\n数据集分支调参", "公开 11 集原始 jsonl、\nPR #326、纯 Triton 核、\n离线一键复验脚本", "HF_HUB_OFFLINE=1\n单进程独立运行；\n707 张量无损转换"],
    ]
    cw_list = [1.55, 1.72, 1.76, 1.563]
    rh_list = [0.42, 1.12, 1.12, 1.12, 1.04]
    tsh = slide.shapes.add_table(len(rows) + 1, 4, Inches(rx), Inches(1.48),
                                 Inches(rw), Inches(sum(rh_list)))
    tbl = tsh.table
    for ci, cw in enumerate(cw_list):
        tbl.columns[ci].width = Inches(cw)
    for ri, rh in enumerate(rh_list):
        tbl.rows[ri].height = Inches(rh)

    for ci, htext in enumerate(headers):
        cell = tbl.cell(0, ci)
        cell.fill.solid()
        cell.fill.fore_color.rgb = C_NAVY
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_cell_margins(cell, 0.05, 0.05, 0.03, 0.03)
        set_cell_border(cell, "1F3A5F", 0.5)
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = htext
        r.font.size = Pt(8.6)
        r.font.bold = True
        r.font.color.rgb = C_WHITE
        set_east_asian_font(r)

    for ri, rdata in enumerate(rows, start=1):
        bg = C_RED_PALE if ri in (1, 2) and ri == 2 else (C_WHITE if ri % 2 == 1 else C_BG_LIGHT)
        for ci, val in enumerate(rdata):
            cell = tbl.cell(ri, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = C_WHITE if ri % 2 == 1 else C_BG_LIGHT
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            set_cell_margins(cell, 0.06, 0.06, 0.04, 0.04)
            set_cell_border(cell, "D9D9D9", 0.6)
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT
            p.line_spacing = 1.18
            r = p.add_run()
            r.text = val
            r.font.size = Pt(8.0)
            r.font.bold = (ci == 0)
            r.font.color.rgb = C_RED_DARK if (ci == 3 and ri <= 3) else (C_NAVY if ci == 0 else C_TEXT)
            set_east_asian_font(r)


def build_slide_05_dual_track(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="双轨策略：2.04B 轻量单模型卡位帕累托前沿，20.39B 级联旗舰冲击极限精度天花板",
        subtitle="开源产品矩阵对比：同时覆盖低成本商用部署（1206-hf）与学术/标杆极限能力验证（pro-1212-hf）",
        page_num=5,
        chapter_idx=1,
        viewpoint_label="架构启示：",
        viewpoint_text="“轻量高性价比单模型 + 旗舰级联天花板”的双轨发布策略，既抢占榜单心智又保障商业落地可行，是企业级开源最成熟的打法。",
    )

    headers = ["对比维度", "aispeech-ASR-1206-hf（轻量单模型）", "aispeech-ASR-pro-1212-hf（旗舰集成系统）"]
    rows = [
        ("模型定位与榜单排名", "开放权重单模型第 2 · 入选榜单 PARETO 帕累托前沿", "开放权重榜 62 强第 1 · 全榜 89 强第 2 · 盲测全榜第 1"),
        ("架构与参数规模", "Transformers 原生 Qwen3-ASR 单模型 · 2.04B（上游标 1.7B）", "8 常驻异构模型 + 可切换 158MB LoRA · 总计 20.39B"),
        ("精度与显存占用", "BF16 单文件 4.08 GB（无量化），单卡轻松部署", "BF16 常驻 39.01 GiB / 峰值 58.98 GiB（建议 80GB A800/H200）"),
        ("训练 / 优化范式", "Musci-ASR-qwen-1019 → SURE-Tagger SFT → GSPO(WER+READ)", "ProAW5PlusEngine 逐句独立三级级联 + 双增强 + 双向 Bayes-READ"),
        ("9 集榜单总均 / 盲测", "5.30%（反推盲测 2 集均值 ~7.26%）", "4.70%（盲测 2 集 6.89%，自然对话 11.41% 全榜第 1）"),
        ("7 公开集官方均值 WER", "4.74%（HF Jobs H200 · num_beams=3 · bs=64）", "4.07%（4.066%, A800 · bs=256 · 降幅 −0.67 pt / −14.2%）"),
        ("强噪与扩展集表现", "URGENT24 8.34% · VoiceCodeBench 3.29% (CTEM 89.88%)", "URGENT24 6.24% (−25.2% rel.) · LS clean/other 0.89% / 1.81%"),
        ("推理吞吐 (RTFx)", "290× 池化（H200，SPGI 达 318×，VCB 122×）", "81.63× 池化（A800，SPGI 149.8×，强噪 URGENT24 9.42×）"),
        ("生态依赖与免编译", "Transformers ≥5.26 原生加载，无需 qwen-asr / remote_code", "单 Python 3.12 进程，纯 Triton Mamba 核 + 纯 PyTorch Dream-GSR"),
        ("开源许可与商用就绪", "Apache-2.0（可直接商用，继承 Qwen3-ASR / Musci）", "Mixed 混合协议（含 nvidia/RE-USE NSCLv1 非商用，商用需替换）"),
    ]
    col_w = [2.25, 4.98, 5.143]
    rh_list = [0.40] + [0.395] * len(rows)
    tsh = slide.shapes.add_table(len(rows) + 1, 3, Inches(MARGIN_X), Inches(1.16),
                                 Inches(CONTENT_W), Inches(sum(rh_list)))
    tbl = tsh.table
    for ci, cw in enumerate(col_w):
        tbl.columns[ci].width = Inches(cw)
    for ri, rh in enumerate(rh_list):
        tbl.rows[ri].height = Inches(rh)

    for ci, htext in enumerate(headers):
        cell = tbl.cell(0, ci)
        cell.fill.solid()
        cell.fill.fore_color.rgb = C_RED if ci == 2 else C_NAVY
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_cell_margins(cell, 0.08, 0.08, 0.03, 0.03)
        set_cell_border(cell, "C7000B" if ci == 2 else "1F3A5F", 0.6)
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER if ci > 0 else PP_ALIGN.LEFT
        r = p.add_run()
        r.text = htext
        r.font.size = Pt(9.3)
        r.font.bold = True
        r.font.color.rgb = C_WHITE
        set_east_asian_font(r)

    for ri, (dim, v1, v2) in enumerate(rows, start=1):
        row_bg = C_WHITE if ri % 2 == 1 else C_BG_LIGHT
        for ci, val in enumerate((dim, v1, v2)):
            cell = tbl.cell(ri, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = C_RED_PALE if (ci == 2 and ri in (1, 5, 6, 7)) else (C_NAVY_PALE if (ci == 1 and ri in (1, 10)) else row_bg)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            set_cell_margins(cell, 0.08, 0.08, 0.03, 0.03)
            set_cell_border(cell, "D9D9D9", 0.55)
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT
            r = p.add_run()
            r.text = val
            r.font.size = Pt(8.25)
            r.font.bold = (ci == 0) or (ri in (1, 5, 6, 7, 10) and ci > 0)
            r.font.color.rgb = C_RED_DARK if (ci == 2 and ri in (1, 5, 6, 7, 10)) else (C_NAVY if (ci == 1 and ri in (1, 10)) else C_TEXT)
            set_east_asian_font(r)

    # Bottom 3 selection guidance cards
    cards = [
        ("优先选 1206-hf", "商业在线服务与端侧/私有化首选", "4.08 GB 单文件 + Apache-2.0 纯净协议 + 290× 高吞吐，适合低成本规模化 API 或作为企业二次微调基座。", C_NAVY),
        ("优先选 pro-1212-hf", "学术标杆 / 离线高精转写 / 强噪诊断", "4.07% 公开均值与 6.24% 极强噪识别，适合做伪标签教师模型（Teacher Distillation）与离线难例质检。", C_RED),
        ("关键注意项", "RTFx 不可跨卡直比 & 英文限定", "1206-hf 的 290× 测于 H200，1212-hf 的 81.6× 测于 A800；两款均仅针对英文完成官方评测与优化。", C_MUTED),
    ]
    cw, ch, gap = (CONTENT_W - 0.36) / 3, 0.86, 0.18
    cy = 5.62
    for i, (tag, head, desc, col) in enumerate(cards):
        cx = MARGIN_X + i * (cw + gap)
        add_rect(slide, cx, cy, cw, ch, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.75)
        add_rect(slide, cx, cy, 0.055, ch, fill=col, border=None)
        add_textbox(slide, cx + 0.15, cy + 0.08, 1.35, 0.22,
                    text=tag, font_size=8.0, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, cx + 1.48, cy + 0.06, cw - 1.60, 0.24,
                    text=head, font_size=8.8, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, cx + 0.15, cy + 0.34, cw - 0.28, 0.46,
                    text=desc, font_size=7.9, color=C_SUB, line_spacing=1.18, margin=(0, 0, 0, 0))


def build_slide_06_cascade_arch(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="系统总图：ProAW5PlusEngine 以“逐句三级级联 + SNR 门控”编排 8 大模型达 81.6× 实时",
        subtitle="拒绝跨句统计与数据集分支作弊：每条音频独立流经双范式快筛、噪声底线守卫与极强噪生成验音",
        page_num=6,
        chapter_idx=1,
        viewpoint_label="架构启示：",
        viewpoint_text="通过“干净早退 + 强噪重算”的动态算力分配与跨范式异构互补（Audio-LLM / AED / CTC-LLM / TDT / TTS），兼得极限精度与可用吞吐。",
    )

    # Left 56%: Native 3-stage ProAW5PlusEngine architecture diagram
    lx, lw = MARGIN_X, 6.96
    add_textbox(slide, lx, 1.13, lw, 0.24,
                text="ProAW5PlusEngine 三级自适应级联执行流（逐句独立、零跨句归一化）",
                font_size=9.7, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))

    # Input bar
    add_rect(slide, lx, 1.42, lw, 0.38, fill=C_NAVY, border=None, rounded=True)
    add_textbox(slide, lx, 1.42, lw, 0.38,
                text="输入音频（16 kHz 单声道 / 长音频分块）  ·  无 dataset 分支 / 无跨句统计量",
                font_size=8.8, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_arrow_down(slide, lx + 2.35, 1.82, w=0.14, h=0.14, color=C_NAVY)

    # Stage 1
    s1y, s1h = 1.98, 0.90
    add_rect(slide, lx, s1y, 5.05, s1h, fill=C_NAVY_PALE, border=C_NAVY, border_pt=0.9)
    add_pill(slide, lx + 0.12, s1y + 0.10, 0.90, 0.23, "Stage 1", fg=C_WHITE, bg=C_NAVY, border=C_NAVY, font_size=7.6)
    add_textbox(slide, lx + 1.10, s1y + 0.08, 3.8, 0.27,
                text="双范式快一致门控（Fast Agreement Gate）",
                font_size=9.2, bold=True, color=C_BLACK, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_textbox(slide, lx + 0.14, s1y + 0.40, 4.78, 0.44,
                text="并行运行 aispeech-ASR-1206-hf (Audio-LLM) + thewhisper-large-v3-turbo (静态 KV 贪心)\n归一化假说完全一致 → 立刻早退（干净集 RTFx 达 119–150×）",
                font_size=7.8, color=C_TEXT, line_spacing=1.24, margin=(0, 0, 0, 0))
    add_arrow_right(slide, lx + 5.12, s1y + 0.36, w=0.22, h=0.16, color=C_GREEN_TXT)
    add_rect(slide, lx + 5.42, s1y + 0.18, 1.54, 0.54, fill=C_GREEN_BG, border=C_GREEN_TXT, border_pt=0.8, rounded=True)
    add_textbox(slide, lx + 5.42, s1y + 0.18, 1.54, 0.54,
                text="一致即输出\n(早退 Fast Exit)", font_size=7.9, bold=True, color=C_GREEN_TXT,
                align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    add_textbox(slide, lx + 2.58, 2.89, 2.1, 0.18, text="不一致分歧样本 ↓", font_size=7.2, bold=True, color=C_RED, margin=(0, 0, 0, 0))
    add_arrow_down(slide, lx + 2.35, 2.90, w=0.14, h=0.14, color=C_RED)

    # Stage 2
    s2y, s2h = 3.07, 0.88
    add_rect(slide, lx, s2y, 5.05, s2h, fill=C_BG_LIGHT, border=C_BORDER_STRONG, border_pt=0.9)
    add_pill(slide, lx + 0.12, s2y + 0.10, 0.90, 0.23, "Stage 2", fg=C_WHITE, bg=C_SUB, border=C_SUB, font_size=7.6)
    add_textbox(slide, lx + 1.10, s2y + 0.08, 3.8, 0.27,
                text="噪声底线守卫升级（Noise-Floor Guarded）",
                font_size=9.2, bold=True, color=C_BLACK, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_textbox(slide, lx + 0.14, s2y + 0.40, 4.78, 0.42,
                text="引入第 3 模型 ishiki-asr-1.0 仲裁；若 2/3 同意且未触发噪声守卫即退出。\n守卫条件：dyn_db < 18 dB  ∧  词数 ≥ 3  ∧  内联 snr_tfg < 10 dB → 强制升入 Stage 3",
                font_size=7.75, color=C_TEXT, line_spacing=1.24, margin=(0, 0, 0, 0))
    add_arrow_right(slide, lx + 5.12, s2y + 0.35, w=0.22, h=0.16, color=C_GREEN_TXT)
    add_rect(slide, lx + 5.42, s2y + 0.17, 1.54, 0.54, fill=C_GREEN_BG, border=C_GREEN_TXT, border_pt=0.8, rounded=True)
    add_textbox(slide, lx + 5.42, s2y + 0.17, 1.54, 0.54,
                text="2/3 同意且干净\n(安全早退)", font_size=7.8, bold=True, color=C_GREEN_TXT,
                align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    add_textbox(slide, lx + 2.58, 3.96, 2.5, 0.18, text="强分歧 / 触发低 SNR 守卫 ↓", font_size=7.2, bold=True, color=C_RED, margin=(0, 0, 0, 0))
    add_arrow_down(slide, lx + 2.35, 3.97, w=0.14, h=0.14, color=C_RED)

    # Stage 3 Big Box
    s3y, s3h = 4.14, 2.32
    add_rect(slide, lx, s3y, lw, s3h, fill=C_RED_PALE, border=C_RED, border_pt=1.0)
    add_pill(slide, lx + 0.12, s3y + 0.09, 0.90, 0.23, "Stage 3", fg=C_WHITE, bg=C_RED, border=C_RED, font_size=7.6)
    add_textbox(slide, lx + 1.10, s3y + 0.07, 5.6, 0.27,
                text="四范式双向 Bayes-READ + 双路径增强/解耦修复（难例深度仲裁区）",
                font_size=9.2, bold=True, color=C_RED_DARK, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    # Sub-box A: Discriminative Enhancement
    add_rect(slide, lx + 0.14, s3y + 0.40, 3.28, 0.94, fill=C_WHITE, border=C_NAVY_BORDER, border_pt=0.75)
    add_textbox(slide, lx + 0.24, s3y + 0.45, 3.08, 0.22,
                text="判别增强解码视图（SNR<8dB 或 <10∧dyn<18）", font_size=7.6, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    add_textbox(slide, lx + 0.24, s3y + 0.69, 3.08, 0.58,
                text="• nvidia/RE-USE (9.61M SEMamba, 0.5 OA)\n• wyz/tfgridnet_for_urgent24 (TF-GridNetV3)\n→ 供 5 款 ASR 产生多视角候选假说",
                font_size=7.45, color=C_TEXT, line_spacing=1.22, margin=(0, 0, 0, 0))

    # Sub-box B: Severe-noise <5dB Dual Insurance
    add_rect(slide, lx + 3.54, s3y + 0.40, 3.28, 0.94, fill=C_WHITE, border=C_RED_MID, border_pt=0.8)
    add_textbox(slide, lx + 3.64, s3y + 0.45, 3.08, 0.22,
                text="极强噪双保险（严格 snr_tfg < 5.0 dB）", font_size=7.6, bold=True, color=C_RED, margin=(0, 0, 0, 0))
    add_textbox(slide, lx + 3.64, s3y + 0.69, 3.08, 0.58,
                text="• TIMUSE/Dream-GSR 162M：仅作第 3 声学参考\n  流形供 Tri-Token READ（永不直出文本）\n• Audio-GER-2B-LoRA：多模态纠错候选",
                font_size=7.45, color=C_TEXT, line_spacing=1.22, margin=(0, 0, 0, 0))

    # Bottom Fusion Strip inside Stage 3
    add_rect(slide, lx + 0.14, s3y + 1.44, 6.68, 0.75, fill=C_WHITE, border=C_NAVY, border_pt=0.85)
    add_textbox(slide, lx + 0.24, s3y + 1.50, 6.48, 0.22,
                text="四范式双向打分与 Medoid-Pivot 词混淆网络（WCN）融合输出",
                font_size=8.1, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    add_textbox(slide, lx + 0.24, s3y + 1.74, 6.48, 0.40,
                text="前向长度校准 NLL：0.6·Audio-LLM (1206) + 0.6·CTC-LLM (Granite) + 0.4·AED (Whisper)\n+ 反向 TTS 声学差异：1.0·Fun-CosyVoice3-0.5B READ（干净 T=20 / 强噪双域 T=12）→ 最终最优转写",
                font_size=7.4, color=C_TEXT, line_spacing=1.22, margin=(0, 0, 0, 0))

    # Right 42%: 8+1 Resident Models Roster Table
    rx, rw = lx + lw + 0.26, CONTENT_W - lw - 0.26  # 5.153 in
    add_textbox(slide, rx, 1.13, rw, 0.24,
                text="8 大常驻异构模型 + 1 个可切换 LoRA 全清单（总参 20.39B）",
                font_size=9.5, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))

    headers = ["模型组件", "技术范式 / 角色", "许可协议"]
    roster = [
        ("aispeech-ASR-1206-hf", "Audio-LLM (2.04B) · S1/S3锚点+NLL", "Apache-2.0"),
        ("thewhisper-large-v3-turbo", "AED · S1静态KV贪心+S3 NLL", "CC-BY-4.0"),
        ("ishiki-asr-1.0 (+Parakeet)", "异构融合/TDT (0.6B) · S2/S3候选", "CC-BY-4.0"),
        ("granite-speech-5.0-2b", "CTC-LLM · CTC自投机+S3 NLL", "Apache-2.0"),
        ("wyz/tfgridnet_for_urgent24", "TF-GridNetV3 · 内联SNR+判别增强", "CC-BY-4.0"),
        ("nvidia/RE-USE (9.61M)", "SEMamba · 纯Triton零编译增强", "NSCLv1*"),
        ("Fun-CosyVoice3-0.5B", "TTS (506M) · 反向READ验音", "Apache-2.0"),
        ("TIMUSE/Dream-GSR 162M", "掩码语义DLM+CFM · 第3验音流形", "Apache/MIT"),
        ("Audio-GER-2B-LoRA", "158MB r=32 · <5dB 零基座显存", "Apache-2.0"),
    ]
    cw_r = [1.96, 2.24, 0.953]
    rh_r = [0.36] + [0.43] * len(roster)
    tsh = slide.shapes.add_table(len(roster) + 1, 3, Inches(rx), Inches(1.42),
                                 Inches(rw), Inches(sum(rh_r)))
    tbl = tsh.table
    for ci, cw in enumerate(cw_r):
        tbl.columns[ci].width = Inches(cw)
    for ri, rh in enumerate(rh_r):
        tbl.rows[ri].height = Inches(rh)

    for ci, htext in enumerate(headers):
        cell = tbl.cell(0, ci)
        cell.fill.solid()
        cell.fill.fore_color.rgb = C_NAVY
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_cell_margins(cell, 0.04, 0.04, 0.02, 0.02)
        set_cell_border(cell, "1F3A5F", 0.5)
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER if ci == 2 else PP_ALIGN.LEFT
        r = p.add_run()
        r.text = htext
        r.font.size = Pt(7.9)
        r.font.bold = True
        r.font.color.rgb = C_WHITE
        set_east_asian_font(r)

    for ri, (mn, role, lic) in enumerate(roster, start=1):
        is_aisp = ri in (1, 8, 9)
        is_nc = "NSCLv1" in lic
        for ci, val in enumerate((mn, role, lic)):
            cell = tbl.cell(ri, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = C_RED_PALE if is_aisp else (C_WHITE if ri % 2 == 1 else C_BG_LIGHT)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            set_cell_margins(cell, 0.045, 0.04, 0.02, 0.02)
            set_cell_border(cell, "D9D9D9", 0.55)
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if ci == 2 else PP_ALIGN.LEFT
            r = p.add_run()
            r.text = val
            r.font.size = Pt(7.2 if ci == 1 else 7.35)
            r.font.bold = (ci == 0) or (ci == 2 and is_nc)
            r.font.color.rgb = C_RED_DARK if (is_nc and ci == 2) else (C_BLACK if ci == 0 else C_TEXT)
            set_east_asian_font(r)

    # Footprint summary card below table
    add_rect(slide, rx, 5.76, rw, 0.70, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.75)
    add_textbox(slide, rx + 0.14, 5.82, rw - 0.26, 0.58,
                text="内存与工程脚注：单进程 Python 3.12 常驻 BF16 显存 39.01 GiB（bs=256 峰值 58.98 GiB）；*NSCLv1 为 NVIDIA 非商用研究许可，企业商用前需替换 nvidia/RE-USE 模块。",
                font_size=7.6, color=C_SUB, line_spacing=1.24, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))


def build_slide_07_sure_gspo(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="核心技术一：SURE-Tagger 结构化靶向选数 + GSPO(WER+READ) 强化学习，锻造 2.04B 底座",
        subtitle="单模型 aispeech-ASR-1206-hf 训练全景：将高质量数据筛选与声学一致性强化学习结合，拿下 PARETO 前沿",
        page_num=7,
        chapter_idx=1,
        viewpoint_label="技术启示：",
        viewpoint_text="1206-hf 的成功证明：在 2B 级轻量化参数规模下，“结构化选对数据 + 声学一致性 RL 对齐”比单纯扩大无过滤语料更具决定性。",
    )

    lx, lw = MARGIN_X, 6.72
    add_textbox(slide, lx, 1.14, lw, 0.24,
                text="① 数据引擎｜SURE-Tagger 轻量专家采证与证据融合（arXiv:2610.32198v2 Fig.2）",
                font_size=9.5, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    add_image_fit(
        slide, FIG_DIR / "fig_sure_overview.png",
        x=lx, y=1.41, w=lw, h=3.26, pad=0.05,
        frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="出处：SURE-Tagger Fig.2；1.95–3.11B 专家采证 + LLM 融合 + 显式 null 拒答，筛选精准多场景英文语料。"
    )

    # Native 2-stage training pipeline diagram below Fig 2
    add_textbox(slide, lx, 4.78, lw, 0.24,
                text="② 1206-hf 两阶段后训练管线（从 Musci-ASR-qwen-1019 出发）",
                font_size=9.5, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    psteps = [
        ("上游基座", "Musci-ASR-qwen-1019\n(Qwen3-ASR-1.7B 微调)", C_BG_GRAY, C_BORDER_STRONG, C_BLACK),
        ("Stage 1 · 全参 SFT", "SURE-Tagger 筛选\n8 公开集+内部伪标英文", C_NAVY_PALE, C_NAVY, C_NAVY),
        ("Stage 2 · GSPO RL", "WER + READ 复合奖励\nEncoder 全参 + LM LoRA", C_RED_PALE, C_RED, C_RED),
        ("无损 HF 发布", "合并 LoRA · 707 张量\n2.04B · BF16 · 4.08 GB", C_WHITE, C_NAVY, C_BLACK),
    ]
    pw, ph, pgap = 1.53, 1.18, 0.20
    py = 5.08
    for i, (pt, pd, pf, pb, pc) in enumerate(psteps):
        px = lx + i * (pw + pgap)
        add_rect(slide, px, py, pw, ph, fill=pf, border=pb, border_pt=0.9, rounded=True)
        add_rect(slide, px, py, pw, 0.05, fill=pc, border=None)
        add_textbox(slide, px + 0.08, py + 0.14, pw - 0.16, 0.28,
                    text=pt, font_size=8.6, bold=True, color=pc, align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))
        add_textbox(slide, px + 0.08, py + 0.48, pw - 0.16, 0.60,
                    text=pd, font_size=7.4, color=C_TEXT, align=PP_ALIGN.CENTER, line_spacing=1.22, margin=(0, 0, 0, 0))
        if i < 3:
            add_arrow_right(slide, px + pw + 0.03, py + ph / 2 - 0.06, w=0.14, h=0.12, color=C_RED if i >= 1 else C_NAVY)

    # Right 43%: 3 detailed cards + compact KPI strip
    rx, rw = lx + lw + 0.28, CONTENT_W - lw - 0.28  # 5.373 in
    cards = [
        ("1", "SURE-Tagger 解决“盲采污染与长尾失衡”", C_NAVY,
         "• 构建 5 层半结构化属性表征（L1 词汇 / L2 说话人 / L3 时序 / L4 副语言 / L5 声学 + D 描述），以显式 null 区分证据不足与确认否定。\n• 跨库聚类误差方差解释力 η²=0.348（Caption 仅 0.022，15.8×），在独立论文 1h 微调实验中令 Qwen3-ASR 降错 14.3%（随机 +12.3%）。"),
        ("2", "GSPO + READ 复合奖励打通“声学 grounding”", C_RED,
         "• 在 8 大英文源训练集（LibriSpeech、AMI、Earnings22、GigaSpeech、SPGISpeech、\n  URGENT24、Monsoon、VoxPopuli）+ 内部英文数据完成零重叠核查。\n• RL 阶段采用复合奖励（标准 WER 奖励 + READ 反向声学一致性信号），冻结式合并 LM LoRA（音频编码器全参更新），提升噪声/口语鲁棒性。"),
        ("3", "无损工程转换与代码场景高保真验证", C_NAVY,
         "• 707 张量逐一比特级核验无损转换为 Transformers 原生 Qwen3-ASR 格式（修复 lm_head tie_word_embeddings 别名，移除多余 auto_map）。\n• VoiceCodeBench 实测 WER 仅 3.29%，Qwen3.8-27B 裁判 CTEM 实体匹配高达 89.88%（1,332 / 1,482 实体，任务成功率 61.33%）。"),
    ]
    cy, ch, cgap = 1.24, 1.38, 0.14
    for num, head, col, body in cards:
        add_rect(slide, rx, cy, rw, ch, fill=C_WHITE, border=C_BORDER_STRONG, border_pt=0.75)
        add_badge(slide, rx + 0.13, cy + 0.13, num, size=0.23, bg=col, font_size=8.3)
        add_textbox(slide, rx + 0.43, cy + 0.10, rw - 0.56, 0.28,
                    text=head, font_size=9.3, bold=True, color=col, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_rect(slide, rx + 0.13, cy + 0.42, rw - 0.26, 0.01, fill=C_BORDER, border=None)
        add_textbox(slide, rx + 0.14, cy + 0.48, rw - 0.26, 0.84,
                    text=body, font_size=8.0, color=C_TEXT, line_spacing=1.22, margin=(0, 0, 0, 0))
        cy += ch + cgap

    # Bottom 3 KPI mini-cards on right
    mk = [("4.74%", "Public-7 WER", C_RED), ("290×", "H200 池化 RTFx", C_NAVY), ("89.88%", "VCB 实体匹配", C_RED)]
    mw, mgap = (rw - 0.20) / 3, 0.10
    for i, (num, lab, col) in enumerate(mk):
        mx = rx + i * (mw + mgap)
        add_rect(slide, mx, 5.76, mw, 0.64, fill=C_BG_LIGHT, border=C_BORDER, border_pt=0.75)
        add_textbox(slide, mx, 5.81, mw, 0.31, text=num, font_size=13.5, bold=True, color=col,
                    align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_textbox(slide, mx, 6.13, mw, 0.22, text=lab, font_size=7.6, color=C_SUB,
                    align=PP_ALIGN.CENTER, margin=(0, 0, 0, 0))


def build_slide_08_read(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="核心技术二：READ 用预训练 TTS 反向打分消除判别同源盲区，升级四范式双向 Bayes-READ",
        subtitle="Interspeech 2026（arXiv:2606.04680v2）：无需参考文本、无需额外训练，从生成逆向度量候选假说与音频的声学差异",
        page_num=8,
        chapter_idx=1,
        viewpoint_label="技术启示：",
        viewpoint_text="当多套前向 ASR 模型在强噪与同音词上同时犯错时，反向 TTS 声学一致性打分提供了正交的物理约束，比纯文本 LM 更能纠偏“像人话但听错”的幻觉。",
    )

    # Left 50%: Both original READ figures stacked + formula box
    lx, lw = MARGIN_X, 6.22
    add_textbox(slide, lx, 1.13, lw, 0.22,
                text="① 帧级声学差异定位（READ 原文 Fig.4：精准捕获漏词 <Del> 与错词 lit/leased）",
                font_size=8.8, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    add_image_fit(slide, FIG_DIR / "fig_read_case.png",
                  x=lx, y=1.37, w=lw, h=2.34, pad=0.05,
                  frame_border=C_BORDER, frame_fill=C_WHITE,
                  caption="出处：arXiv:2606.04680v2 Fig.4；两假说差异峰值精确落在文本出错的时间帧上。",
                  caption_h=0.19, caption_size=7.0)

    add_textbox(slide, lx, 3.76, lw, 0.22,
                text="② 分段最小化 READ 组合（READ 原文 Fig.2：保留共识段，仅对分歧段择优）",
                font_size=8.8, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    add_image_fit(slide, FIG_DIR / "fig_read_segment.png",
                  x=lx, y=4.00, w=lw, h=1.68, pad=0.05,
                  frame_border=C_BORDER, frame_fill=C_WHITE,
                  caption="出处：arXiv:2606.04680v2 Fig.2；无需 ROVER 强行多数票，有效抵御脆性模型拖累。",
                  caption_h=0.19, caption_size=7.0)

    # Formula box
    add_rect(slide, lx, 5.75, lw, 0.72, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.8)
    add_textbox(slide, lx + 0.14, 5.80, lw - 0.28, 0.21,
                text="反向声学差异定义（READ）", font_size=8.0, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    add_textbox(slide, lx + 0.14, 6.02, lw - 0.28, 0.36,
                text="READ(y | x) = −log P_TTS( x_tok | y )   (值越低，文本假说与音频越一致)",
                font_size=9.6, bold=True, color=C_BLACK, font_name=FONT_MONO,
                valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    # Right 47%: Paper evidence table + Quad-Paradigm formula + system impact
    rx, rw = lx + lw + 0.28, CONTENT_W - lw - 0.28  # 5.873 in
    cards = [
        ("1", "为何传统集成会失效？前向判别同源盲区", C_NAVY,
         "• 传统 ROVER 或纯文本 LLM 重打分依赖前向 P_ASR(y|x)，在噪声、口音、同音词下各模型往往共享相似语言先验，容易“三人成虎”误杀正确答案。\n• READ 调转方向用自回归 TTS 计算给定文本生成观测语音 token 的条件似然，实现真正无参考（Reference-Free）的声学对齐验音。"),
        ("2", "系统升级：四范式双向 Bayes-READ + Medoid-Pivot WCN", C_RED,
         "• 联合三大前向 ASR 范式的长度校准条件 NLL 与反向 Fun-CosyVoice3-0.5B（506M + CUDA S3 v3 ONNX）READ 声学分，在词混淆网络（WCN）内后验加权投票：\n  前向 0.6·1206(Audio-LLM) + 0.6·Granite(CTC-LLM) + 0.4·Whisper(AED)  +  反向 1.0·READ\n• 若 Stage-3 各模型全票一致则跳过 READ，避免无谓算力浪费。"),
    ]
    cy = 1.16
    for (num, head, col, body), ch in zip(cards, (1.14, 1.40)):
        add_rect(slide, rx, cy, rw, ch, fill=C_WHITE, border=C_BORDER_STRONG, border_pt=0.75)
        add_badge(slide, rx + 0.13, cy + 0.10, num, size=0.22, bg=col, font_size=8.2)
        add_textbox(slide, rx + 0.42, cy + 0.08, rw - 0.54, 0.26,
                    text=head, font_size=9.2, bold=True, color=col, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_rect(slide, rx + 0.13, cy + 0.37, rw - 0.26, 0.01, fill=C_BORDER, border=None)
        add_textbox(slide, rx + 0.14, cy + 0.42, rw - 0.26, ch - 0.47,
                    text=body, font_size=7.75, color=C_TEXT, line_spacing=1.20, margin=(0, 0, 0, 0))
        cy += ch + 0.12

    # Compact READ paper table (0dB noisy + N-Best highlights)
    add_textbox(slide, rx, 3.96, rw, 0.23,
                text="READ 原文核心实测（Interspeech 2026 表 1 & 表 3）",
                font_size=9.0, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    headers = ["实验场景 / 数据集", "基线 / 最优单系", "ROVER", "READ 方案", "相对变化"]
    tdata = [
        ("N-Best · TALCS-test", "18.94% (1-best)", "—", "14.98%", "−20.91%"),
        ("N-Best · SWBD-test", "15.02% (1-best)", "—", "11.93%", "−20.57%"),
        ("N-Best · SPGI-val", "4.24% (1-best)", "—", "3.33%", "−21.46%"),
        ("0 dB 强噪 · LS-clean", "6.81% (Best)", "11.53%", "4.87%", "−28.5%"),
        ("0 dB 强噪 · TALCS-test", "41.63% (Best)", "46.31%", "30.03%", "−27.9%"),
    ]
    cw_t = [1.80, 1.15, 0.78, 0.96, 1.183]
    rh_t = [0.32] + [0.29] * len(tdata)
    tsh = slide.shapes.add_table(len(tdata) + 1, 5, Inches(rx), Inches(4.21),
                                 Inches(rw), Inches(sum(rh_t)))
    tbl = tsh.table
    for ci, cw in enumerate(cw_t):
        tbl.columns[ci].width = Inches(cw)
    for ri, rh in enumerate(rh_t):
        tbl.rows[ri].height = Inches(rh)
    for ci, ht in enumerate(headers):
        c = tbl.cell(0, ci)
        c.fill.solid()
        c.fill.fore_color.rgb = C_NAVY
        c.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_cell_margins(c, 0.03, 0.03, 0.015, 0.015)
        set_cell_border(c, "1F3A5F", 0.5)
        p = c.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
        r = p.add_run()
        r.text = ht
        r.font.size = Pt(7.6)
        r.font.bold = True
        r.font.color.rgb = C_WHITE
        set_east_asian_font(r)
    for ri, row in enumerate(tdata, start=1):
        for ci, val in enumerate(row):
            c = tbl.cell(ri, ci)
            c.fill.solid()
            c.fill.fore_color.rgb = C_RED_PALE if ci in (3, 4) else (C_WHITE if ri % 2 == 1 else C_BG_LIGHT)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            set_cell_margins(c, 0.035, 0.03, 0.015, 0.015)
            set_cell_border(c, "D9D9D9", 0.5)
            p = c.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
            r = p.add_run()
            r.text = val
            r.font.size = Pt(7.6)
            r.font.bold = ci in (3, 4)
            r.font.color.rgb = C_RED_DARK if ci in (3, 4) else C_TEXT
            set_east_asian_font(r)

    # Bottom system gain pill
    add_rect(slide, rx, 6.13 - 0.02, rw, 0.36, fill=C_RED_PALE, border=C_RED_MID, border_pt=0.7)
    add_textbox(slide, rx + 0.10, 6.11, rw - 0.20, 0.36,
                text="系统实测增益：引入 RE-USE+READ 将 Public-7 从 4.21%→4.09%；升级双向 Bayes-READ 再降至 4.08%（URGENT24 6.46%→6.35%）。",
                font_size=7.45, bold=True, color=C_RED_DARK, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))


def build_slide_09_timuse(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="核心技术三：TIMUSE 文本初始化掩码修复 + “判别解码/生成验音”解耦，破除生成幻觉魔咒",
        subtitle="arXiv:2610.34814v1（SJTU X-LANCE & AISpeech）：仅在 SNR < 5 dB 极强噪下激活 162M 修复模型，干净集零延迟",
        page_num=9,
        chapter_idx=1,
        viewpoint_label="技术启示：",
        viewpoint_text="“判别增强供 ASR 解码，生成修复只供 READ 验音”，用巧妙的架构解耦同时收获生成模型的谐波修复红利与判别模型的零幻觉下界。",
    )

    lx, lw = MARGIN_X, 6.50
    add_textbox(slide, lx, 1.13, lw, 0.24,
                text="TIMUSE 两阶段通用语音增强框架总览（论文原图 arXiv:2610.34814v1 Fig.1）",
                font_size=9.5, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    add_image_fit(
        slide, FIG_DIR / "fig_timuse_main.png",
        x=lx, y=1.40, w=lw, h=3.92, pad=0.05,
        frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="出处：TIMUSE Fig.1；上：冻结 Whisper 编码器 + LoRA 适配预训练文本 DLM 做掩码语义 token 恢复；下：CFM + 声码器重建 24 kHz 语音。"
    )

    # Tri-Token READ Formula Box below Fig 1
    add_rect(slide, lx, 5.42, lw, 1.04, fill=C_RED_PALE, border=C_RED_MID, border_pt=0.85)
    add_rect(slide, lx, 5.42, 0.06, 1.04, fill=C_RED, border=None)
    add_textbox(slide, lx + 0.16, 5.49, lw - 0.28, 0.24,
                text="核心创新｜Tri-Token READ 三流形声学验证公式（仅 snr_tfg < 5.0 dB ∧ 候选分歧时触发）",
                font_size=8.4, bold=True, color=C_RED, margin=(0, 0, 0, 0))
    add_textbox(slide, lx + 0.16, 5.76, lw - 0.28, 0.34,
                text="READ_tri(y|x) = 0.35·READ(y|x_orig) + 0.40·READ(y|x_RE-USE) + 0.25·READ(y|x_Dream-GSR)",
                font_size=8.35, bold=True, color=C_BLACK, font_name=FONT_MONO,
                valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    add_textbox(slide, lx + 0.16, 6.13, lw - 0.28, 0.26,
                text="严格约束：x_Dream-GSR 永不送入任何 ASR 解码器产生文本候选，彻底阻断离散码本重合成幻觉！",
                font_size=7.8, bold=True, color=C_RED_DARK, margin=(0, 0, 0, 0))

    # Right 45%: 3 mechanism blocks + compact TIMUSE Table 1 comparison
    rx, rw = lx + lw + 0.28, CONTENT_W - lw - 0.28  # 5.593 in
    blocks = [
        ("1", "为何需要“解耦”？离散重合成的两难", C_NAVY,
         "强噪下（SNR < 5 dB）生成式修复可恢复清晰谐波与音素结构，但若把重合成波形直接送入 ASR 解码，码本损失易诱发“听起来很顺、字却改错了”的替换与幻觉。"),
        ("2", "轻量化 Dream-GSR native162m 工程部署", C_RED,
         "161.6M NativeAudioDLM + 分层加权 Whisper-large-v3 编码器 + 9,000 步微调 SenSE CFM DiT + BigVGAN 24kHz。纯 PyTorch 零外部依赖封装，显存仅 3.21 GiB，干净集耗时 0.00s。"),
        ("3", "系统实测净收益（叠加 Audio-GER-2B-LoRA）", C_NAVY,
         "URGENT2024 错词数 1,161 → 1,158（6.26% → 6.24%，相对基础级联 7.19% 净降 13.2%），GigaSpeech −7 词错，AMI 等其余干净集零退化。"),
    ]
    by, bh, bgap = 1.18, 1.00, 0.12
    for num, head, col, body in blocks:
        add_rect(slide, rx, by, rw, bh, fill=C_WHITE, border=C_BORDER_STRONG, border_pt=0.75)
        add_badge(slide, rx + 0.13, by + 0.12, num, size=0.22, bg=col, font_size=8.2)
        add_textbox(slide, rx + 0.42, by + 0.09, rw - 0.54, 0.26,
                    text=head, font_size=9.2, bold=True, color=col, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_textbox(slide, rx + 0.14, by + 0.39, rw - 0.26, 0.55,
                    text=body, font_size=7.95, color=C_TEXT, line_spacing=1.22, margin=(0, 0, 0, 0))
        by += bh + bgap

    # TIMUSE Table 1 benchmark excerpt
    add_textbox(slide, rx, 4.58, rw, 0.23,
                text="TIMUSE 原文 URGENT 2026 系统对比（表 1 摘录，↑ 越高越优）",
                font_size=8.8, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
    headers = ["离散 / 连续方法", "OVRL↑", "BAK↑", "NISQA↑", "CAcc↑", "SpkSim↑"]
    rows = [
        ("AnyEnhance (离散)", "2.877", "3.980", "3.189", "53.51", "0.451", False),
        ("Metis-SE (离散)", "3.168", "3.978", "3.901", "74.80", "0.511", False),
        ("UniSE (离散)", "3.196", "3.991", "3.730", "59.22", "0.508", False),
        ("SenSE (离散)", "3.133", "4.054", "3.707", "80.46", "0.592", False),
        ("TIMUSE (本文)", "3.225", "4.093", "4.042", "80.61", "0.640", True),
    ]
    cw_u = [1.85, 0.74, 0.72, 0.76, 0.76, 0.763]
    rh_u = [0.33] + [0.31] * len(rows)
    tsh = slide.shapes.add_table(len(rows) + 1, 6, Inches(rx), Inches(4.84),
                                 Inches(rw), Inches(sum(rh_u)))
    tbl = tsh.table
    for ci, cw in enumerate(cw_u):
        tbl.columns[ci].width = Inches(cw)
    for ri, rh in enumerate(rh_u):
        tbl.rows[ri].height = Inches(rh)
    for ci, ht in enumerate(headers):
        c = tbl.cell(0, ci)
        c.fill.solid()
        c.fill.fore_color.rgb = C_NAVY
        c.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_cell_margins(c, 0.03, 0.03, 0.015, 0.015)
        set_cell_border(c, "1F3A5F", 0.5)
        p = c.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
        r = p.add_run()
        r.text = ht
        r.font.size = Pt(7.6)
        r.font.bold = True
        r.font.color.rgb = C_WHITE
        set_east_asian_font(r)
    for ri, row in enumerate(rows, start=1):
        vals, is_t = row[:-1], row[-1]
        for ci, val in enumerate(vals):
            c = tbl.cell(ri, ci)
            c.fill.solid()
            c.fill.fore_color.rgb = C_RED_PALE if is_t else (C_WHITE if ri % 2 == 1 else C_BG_LIGHT)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            set_cell_margins(c, 0.04, 0.03, 0.015, 0.015)
            set_cell_border(c, "C7000B" if is_t else "D9D9D9", 0.8 if is_t else 0.5)
            p = c.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
            r = p.add_run()
            r.text = val
            r.font.size = Pt(7.8)
            r.font.bold = is_t
            r.font.color.rgb = C_RED_DARK if is_t else C_TEXT
            set_east_asian_font(r)


def build_slide_10_ablation_eng(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="实证复盘：五阶段消融压降强噪 13.2%，零编译单进程封装实现全量离线可审计",
        subtitle="技术报告（docs/TECHNICAL_REPORT.md）完整复盘：每个组件均带来正向可验证收益，并经离线环境端到端检验",
        page_num=10,
        chapter_idx=2,
        viewpoint_label="核心判断：",
        viewpoint_text="顶级开源工程不仅拼精度数字，更拼“零编译易部署 + 逐句无作弊 + 全量 raw jsonl 公开审计”的工程克制与可信度。",
    )

    lx, lw = MARGIN_X, 7.62
    add_image_fit(
        slide, FIG_DIR / "chart_ablation_progression.png",
        x=lx, y=1.18, w=lw, h=4.55, pad=0.04,
        frame_border=C_BORDER, frame_fill=C_WHITE,
        caption="出处：AISpeech/aispeech-ASR-pro-1212-hf TECHNICAL_REPORT.md 表 2 & system.json（NVIDIA A800-SXM4-80GB）。"
    )

    # Bottom takeaway strip under chart
    add_rect(slide, lx, 5.80, lw, 0.66, fill=C_NAVY_PALE, border=C_NAVY_BORDER, border_pt=0.75)
    add_rect(slide, lx, 5.80, 0.055, 0.66, fill=C_NAVY, border=None)
    add_textbox(slide, lx + 0.16, 5.84, lw - 0.28, 0.58,
                text="算力弹性洞察：SPGISpeech（149.8×）、LibriSpeech clean（118.9×）等干净语料大多在 Stage 1 双范式快一致即退出；真正消耗算力的是低 SNR 难例（URGENT24 9.4×），整体池化仍保持 81.63× 实时。",
                font_size=8.0, color=C_BLACK, line_spacing=1.22, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    # Right 36%: Extra benchmarks table + 3 engineering craft cards
    rx, rw = lx + lw + 0.26, CONTENT_W - lw - 0.26  # 4.493 in
    add_textbox(slide, rx, 1.16, rw, 0.24,
                text="1212-hf 扩展集与综合官方成绩（A800）",
                font_size=9.2, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))

    headers = ["数据集 / 汇总", "WER (%)", "错词/总词", "RTFx"]
    ext = [
        ("LibriSpeech clean", "0.89", "474 / 53k", "118.9×"),
        ("LibriSpeech other", "1.81", "956 / 52.8k", "67.8×"),
        ("Test-9 均值 (7+2)", "3.46", "3.463%", "69.1×*"),
        ("URGENT24-Clean", "3.74", "693 / 18.5k", "72.2×"),
        ("VoiceCodeBench", "4.42†", "data_utils 5.48", "47.8×"),
        ("Public-7 池化汇总", "4.07", "4.066%", "81.6×"),
    ]
    cw_e = [1.46, 0.72, 1.43, 0.883]
    rh_e = [0.32] + [0.295] * len(ext)
    tsh = slide.shapes.add_table(len(ext) + 1, 4, Inches(rx), Inches(1.43),
                                 Inches(rw), Inches(sum(rh_e)))
    tbl = tsh.table
    for ci, cw in enumerate(cw_e):
        tbl.columns[ci].width = Inches(cw)
    for ri, rh in enumerate(rh_e):
        tbl.rows[ri].height = Inches(rh)
    for ci, ht in enumerate(headers):
        c = tbl.cell(0, ci)
        c.fill.solid()
        c.fill.fore_color.rgb = C_NAVY
        c.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_cell_margins(c, 0.03, 0.03, 0.015, 0.015)
        set_cell_border(c, "1F3A5F", 0.5)
        p = c.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
        r = p.add_run()
        r.text = ht
        r.font.size = Pt(7.5)
        r.font.bold = True
        r.font.color.rgb = C_WHITE
        set_east_asian_font(r)
    for ri, row in enumerate(ext, start=1):
        is_hl = ri in (3, 6)
        for ci, val in enumerate(row):
            c = tbl.cell(ri, ci)
            c.fill.solid()
            c.fill.fore_color.rgb = C_RED_PALE if is_hl else (C_WHITE if ri % 2 == 1 else C_BG_LIGHT)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            set_cell_margins(c, 0.035, 0.03, 0.015, 0.015)
            set_cell_border(c, "D9D9D9", 0.5)
            p = c.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
            r = p.add_run()
            r.text = val
            r.font.size = Pt(7.35)
            r.font.bold = is_hl and ci in (0, 1)
            r.font.color.rgb = C_RED_DARK if (is_hl and ci in (0, 1)) else C_TEXT
            set_east_asian_font(r)

    add_textbox(slide, rx, 3.55, rw, 0.20,
                text="*宏平均；†compound-aligned 口径（标准 data_utils 为 5.48%）。",
                font_size=6.8, color=C_MUTED, margin=(0, 0, 0, 0))

    # 3 Engineering Craft Cards
    crafts = [
        ("纯 Triton 零编译 Mamba-1 核", C_NAVY,
         "自研 FP32-register Triton selective-scan 替代 mamba-ssm / causal-conv1d CUDA 扩展，strict=True 加载 nvidia/RE-USE 全部 1,416 张量。"),
        ("零额外基座显存可切换 LoRA", C_RED,
         "158 MB Audio-GER-2B-LoRA（39.6M 参数）直接挂载常驻 1206-hf，干净语音调用 disable_adapter_layers() 实现 0.00s 延迟开销。"),
        ("100% 离线复验与原始日志公开", C_NAVY,
         "通过 HF_HUB_OFFLINE=1 脱离仓库独立验证；完整随包开源 eval_results/ 11 集原始 jsonl 与 PR #326 评测脚本，杜绝黑箱。"),
    ]
    cy = 3.84
    for head, col, desc in crafts:
        add_rect(slide, rx, cy, rw, 0.80, fill=C_WHITE, border=C_BORDER_STRONG, border_pt=0.75)
        add_rect(slide, rx, cy, 0.055, 0.80, fill=col, border=None)
        add_textbox(slide, rx + 0.14, cy + 0.08, rw - 0.24, 0.22,
                    text=head, font_size=8.6, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, rx + 0.14, cy + 0.32, rw - 0.24, 0.44,
                    text=desc, font_size=7.45, color=C_TEXT, line_spacing=1.18, margin=(0, 0, 0, 0))
        cy += 0.90


def build_slide_11_commercial(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="产业反哺：强噪鲁棒与帕累托轻量化直击真实痛点，赋能出行、办公、物联三大规模化战场",
        subtitle="技术成果商业化版图（引自新浪财经 2026-12-22 & 极客公园 2026-12-23 公开披露）：评测难题直指真实声学落地痛点",
        page_num=11,
        chapter_idx=2,
        viewpoint_label="产业洞察：",
        viewpoint_text="国际榜首与“近 3,000 万辆上车、1,000+ 政企办公、50+ 终端品类”形成双向飞轮——真实噪声场景牵引顶会攻关，顶会突破反哺终端体验跃升。",
    )

    domains = [
        (
            "01", "智慧出行", C_RED,
            [("60+", "知名汽车品牌"), ("300+", "量产车型"), ("≈3,000万", "累计上车辆")],
            "核心声学挑战",
            "• 高速行车风噪、胎噪、空调声干扰\n• 座舱多音区多人同时交谈与重叠\n• 自由口语、停顿重复与海外多语种口音",
            "榜单技术映射",
            "• URGENT24 强噪 6.24%（−25.2%）→ 抗行车噪声\n• 盲测自然对话 11.41% #1 → 连续自由口语\n• Monsoon 印度口音 2.72% → 出海车型适配",
            "代表场景：智能座舱全双工语音、多音区免唤醒"
        ),
        (
            "02", "智慧办公", C_NAVY,
            [("100+", "海内外高校"), ("1,000+", "政企事业单位"), ("远场抗混响", "会议核心壁垒")],
            "核心声学挑战",
            "• 大会议室远场拾音与强混响（RT60 高）\n• 跨国会议多人轮换、专业术语与口音差异\n• 财报/法务等高实体精度实时转写诉求",
            "榜单技术映射",
            "• AMI 会议 6.03% · Earnings22 3.96% → 会议高准\n• SPGISpeech 1.52% · VoxPopuli 1.34% → 政企财经\n• 与麦克风阵列拾音协同，放大信噪比优势",
            "代表产品：智能吸顶麦、AI 办公本、会议实时转写"
        ),
        (
            "03", "智慧物联", C_NAVY,
            [("50+", "智能终端品类"), ("4.08 GB", "单模型体积"), ("PARETO", "精度/规模前沿")],
            "核心声学挑战",
            "• 终端算力与功耗极度受限（端/边部署）\n• 黑白电/厨卫高噪远场唤醒与控制\n• 具身机器人嘈杂公共环境自然对话",
            "榜单技术映射",
            "• 1206-hf 2.04B 入选帕累托前沿 → 端边友好\n• 290× 高吞吐与轻量化，适配异构算力梯度\n• 强噪解耦修复思路反哺低信噪比远场控制",
            "代表终端：黑白电/厨卫/中控、具身机器人、PC 手机"
        ),
    ]

    pw, gap, py, ph = 3.96, 0.245, 1.18, 4.30
    for i, (num, dtitle, col, metrics, c1h, c1b, c2h, c2b, rep) in enumerate(domains):
        px = MARGIN_X + i * (pw + gap)
        add_rect(slide, px, py, pw, ph, fill=C_WHITE, border=C_BORDER_STRONG, border_pt=0.8)
        add_rect(slide, px, py, pw, 0.48, fill=col, border=None)
        add_textbox(slide, px + 0.16, py, 0.55, 0.48, text=num, font_size=15, bold=True, color=C_WHITE,
                    valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_textbox(slide, px + 0.65, py, 2.8, 0.48, text=dtitle, font_size=13.5, bold=True, color=C_WHITE,
                    valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

        # 3 mini KPI boxes
        mw = (pw - 0.44) / 3
        for j, (mv, ml) in enumerate(metrics):
            mx = px + 0.14 + j * (mw + 0.08)
            add_rect(slide, mx, py + 0.60, mw, 0.72, fill=C_RED_PALE if col == C_RED else C_NAVY_PALE, border=None)
            add_textbox(slide, mx, py + 0.66, mw, 0.34, text=mv, font_size=12.0 if len(mv) <= 6 else 10.2,
                        bold=True, color=col, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
            add_textbox(slide, mx, py + 1.00, mw, 0.25, text=ml, font_size=7.4, color=C_SUB,
                        align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

        # Acoustic Challenges
        add_textbox(slide, px + 0.16, py + 1.44, pw - 0.32, 0.22,
                    text=c1h, font_size=8.8, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_rect(slide, px + 0.16, py + 1.66, pw - 0.32, 0.01, fill=C_BORDER, border=None)
        add_textbox(slide, px + 0.16, py + 1.72, pw - 0.32, 0.88,
                    text=c1b, font_size=8.1, color=C_TEXT, line_spacing=1.28, margin=(0, 0, 0, 0))

        # Benchmark mapping
        add_textbox(slide, px + 0.16, py + 2.66, pw - 0.32, 0.22,
                    text=c2h, font_size=8.8, bold=True, color=col, margin=(0, 0, 0, 0))
        add_rect(slide, px + 0.16, py + 2.88, pw - 0.32, 0.01, fill=col, border=None)
        add_textbox(slide, px + 0.16, py + 2.94, pw - 0.32, 0.88,
                    text=c2b, font_size=8.0, color=C_BLACK, line_spacing=1.28, margin=(0, 0, 0, 0))

        # Bottom representative strip
        add_rect(slide, px + 0.12, py + ph - 0.42, pw - 0.24, 0.30, fill=C_BG_GRAY, border=None)
        add_textbox(slide, px + 0.18, py + ph - 0.42, pw - 0.36, 0.30,
                    text=rep, font_size=7.6, bold=True, color=C_SUB, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))

    # Bottom “模 · 芯 · 云 · 用” full-stack bar
    fy, fh = 5.66, 0.78
    add_rect(slide, MARGIN_X, fy, CONTENT_W, fh, fill=C_BG_LIGHT, border=C_BORDER_STRONG, border_pt=0.75)
    add_textbox(slide, MARGIN_X + 0.18, fy + 0.08, 2.25, 0.62,
                text="“模 · 芯 · 云 · 用”\n全栈自研飞轮",
                font_size=10.5, bold=True, color=C_RED, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.20, margin=(0, 0, 0, 0))
    pillars = [
        ("模 · 模型层", "DFM 大模型 + 1206/1212 语音基座"),
        ("芯 · 芯片端侧", "低功耗语音芯片与阵列拾音算法"),
        ("云 · 云端平台", "柔性全链路对话定制与弹性算力"),
        ("用 · 行业应用", "海量真实 badcase 回流 SURE-Tagger"),
    ]
    sw, sgap = 2.34, 0.15
    for i, (pt, pd) in enumerate(pillars):
        sx = MARGIN_X + 2.32 + i * (sw + sgap)
        add_rect(slide, sx, fy + 0.12, sw, fh - 0.24, fill=C_WHITE, border=C_BORDER, border_pt=0.65)
        add_textbox(slide, sx + 0.10, fy + 0.16, sw - 0.20, 0.22,
                    text=pt, font_size=8.4, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))
        add_textbox(slide, sx + 0.10, fy + 0.39, sw - 0.20, 0.22,
                    text=pd, font_size=7.4, color=C_SUB, margin=(0, 0, 0, 0))
        if i < 3:
            add_arrow_right(slide, sx + sw + 0.015, fy + fh / 2 - 0.06, w=0.12, h=0.12, color=C_RED)


def build_slide_12_risks_takeaways(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_slide_chrome(
        slide,
        title="冷静审视与行业借鉴：直面商用许可、显存延迟与非流式五大边界，提炼四步升级路径",
        subtitle="基于 Model Card Limitations 与许可证文本的客观风控评估，以及对企业级 ASR 团队的可落地启示",
        page_num=12,
        chapter_idx=2,
        viewpoint_label="战略总结：",
        viewpoint_text="开源榜首展示了语音系统的天花板，但真正可规模化落地的关键是“纯净协议的轻量强基座 + 可控合规的级联路由 + 持续的数据飞轮闭环”。",
    )

    # Left 52%: 5 Objective Risk / Boundary Cards
    lx, lw = MARGIN_X, 6.45
    add_textbox(slide, lx, 1.15, lw, 0.25,
                text="客观审视：官方明确披露的五大工程与合规边界",
                font_size=9.8, bold=True, color=C_NAVY, margin=(0, 0, 0, 0))

    risks = [
        ("边界 1 · 商用许可风险", "高危", C_RED,
         "1212-hf 混入 nvidia/RE-USE（NSCLv1 非商用研究许可）及 CC-BY-4.0 组件；仅有 1206-hf（及 Audio-GER-LoRA / CosyVoice3 / Granite）为纯净 Apache-2.0，商用部署必须替换增强器。"),
        ("边界 2 · 显存占用与强噪延迟", "中高", C_RED,
         "1212-hf 常驻 39.01 GiB（bs=256 峰值 58.98 GiB，推荐 80GB 卡）；强噪 URGENT24 吞吐从 81.6× 骤降至 9.42× RTFx，高并发在线场景须严控 Stage-3 触发率。"),
        ("边界 3 · 单语种与功能缺口", "高", C_NAVY,
         "官方仅评测英文（上游 Qwen3-ASR 的 52 语种/方言能力可能已回归）；两款均不提供流式解码、词级时间戳与说话人分离（diarization），长音频依赖外部分块。"),
        ("边界 4 · 非比特级可复现", "中", C_NAVY,
         "BF16 变长批处理下跨 batch 存在微小差异：1206-hf（num_beams=3）在 bs=64 vs 256 间约 2.85% 假说不同（均值差 0.004 pt）；1212-hf 预计单集波动 ~0.05 pt。"),
        ("边界 5 · 榜单均值 ≠ 产线精度", "中", C_NAVY,
         "Earnings22 仅合并为 6 个长通话计分单元，URGENT24 偏极端强噪；无法直接外推至特定医疗/客服/方言业务域，上线前必须使用私有黄金集独立评测。"),
    ]
    ry, rh, rgap = 1.48, 0.89, 0.115
    for rtitle, sev, col, rdesc in risks:
        add_rect(slide, lx, ry, lw, rh, fill=C_WHITE, border=C_BORDER_STRONG, border_pt=0.75)
        add_rect(slide, lx, ry, 0.06, rh, fill=col, border=None)
        add_textbox(slide, lx + 0.15, ry + 0.08, 4.2, 0.24,
                    text=rtitle, font_size=9.1, bold=True, color=C_BLACK, valign=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        add_pill(slide, lx + lw - 0.82, ry + 0.09, 0.68, 0.22, sev,
                 fg=col, bg=C_RED_PALE if col == C_RED else C_NAVY_PALE,
                 border=C_RED_MID if col == C_RED else C_NAVY_BORDER, font_size=7.4)
        add_textbox(slide, lx + 0.15, ry + 0.35, lw - 0.26, 0.48,
                    text=rdesc, font_size=7.7, color=C_TEXT, line_spacing=1.20, margin=(0, 0, 0, 0))
        ry += rh + rgap

    # Right 45%: 4-step actionable industry adoption roadmap
    rx, rw = lx + lw + 0.30, CONTENT_W - lw - 0.30  # 5.623 in
    add_textbox(slide, rx, 1.15, rw, 0.25,
                text="行业团队四步可复制升级路径（借鉴思必驰打法）",
                font_size=9.8, bold=True, color=C_RED_DARK, margin=(0, 0, 0, 0))

    steps = [
        ("01", "先建“条件切片”数据底座（借鉴 SURE-Tagger）", C_NAVY,
         "目标：告别盲目扩量与整库均分",
         "用轻量专业模型 + LLM 构建多维语音属性 Schema，定位自家业务 Top-3 崩溃工况（如短促/强混响/专有名词），按簇误差加权采样。"),
        ("02", "打磨 2B 级 Apache-2.0 强基座（借鉴 1206-hf）", C_RED,
         "目标：单卡 290× 高吞吐与可控商用许可",
         "基于合规基座做“靶向 SFT + GSPO 复合奖励（WER + 声学一致性）”后训练；若做中英文多语，同步保留混合语料与黄金回归集防遗忘。"),
        ("03", "搭合规三级级联做教师/离线质检（借鉴 1212-hf）", C_NAVY,
         "目标：用双范式快筛守住整体成本",
         "用开源商用增强器替代非商用 NSCLv1（nvidia/RE-USE），保留“Stage-1 早退 + SNR 门控升级 + 双向 WCN”框架产出高质量伪标签。"),
        ("04", "极强噪生成修复严格“解耦验音”（借鉴 TIMUSE）", C_RED,
         "目标：吃修复红利、零生成幻觉风险",
         "不要把离散 token 重合成语音直接送进 ASR 解码，而应将其作为声学参考流形配合反向 TTS 打分，或仅在 <5 dB 低信噪比区间保守启用。"),
    ]
    sy, sh, sgap = 1.48, 1.12, 0.145
    for num, stitle, col, sgoal, sdesc in steps:
        add_rect(slide, rx, sy, rw, sh, fill=C_BG_LIGHT if col == C_NAVY else C_RED_PALE,
                 border=C_NAVY_BORDER if col == C_NAVY else C_RED_MID, border_pt=0.8)
        # Left square step badge
        sb = add_rect(slide, rx + 0.12, sy + 0.14, 0.42, 0.42, fill=col, border=None, rounded=True)
        sbtf = sb.text_frame
        sbtf.vertical_anchor = MSO_ANCHOR.MIDDLE
        sbtf.margin_left = sbtf.margin_right = sbtf.margin_top = sbtf.margin_bottom = Inches(0)
        p = sbtf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = num
        r.font.size = Pt(11.0)
        r.font.bold = True
        r.font.color.rgb = C_WHITE
        set_east_asian_font(r)

        add_textbox(slide, rx + 0.64, sy + 0.10, rw - 0.78, 0.25,
                    text=stitle, font_size=9.1, bold=True, color=C_BLACK, margin=(0, 0, 0, 0))
        add_textbox(slide, rx + 0.64, sy + 0.34, rw - 0.78, 0.20,
                    text=sgoal, font_size=7.6, bold=True, color=col, margin=(0, 0, 0, 0))
        add_textbox(slide, rx + 0.14, sy + 0.59, rw - 0.26, 0.47,
                    text=sdesc, font_size=7.65, color=C_TEXT, line_spacing=1.20, margin=(0, 0, 0, 0))
        sy += sh + sgap


def main() -> None:
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    build_slide_01_cover(prs)
    build_slide_02_agenda(prs)
    build_slide_03_leaderboard(prs)
    build_slide_04_org_rnd(prs)
    build_slide_05_dual_track(prs)
    build_slide_06_cascade_arch(prs)
    build_slide_07_sure_gspo(prs)
    build_slide_08_read(prs)
    build_slide_09_timuse(prs)
    build_slide_10_ablation_eng(prs)
    build_slide_11_commercial(prs)
    build_slide_12_risks_takeaways(prs)

    OUT_PPTX.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(OUT_PPTX))
    print(f"Saved PPTX: {OUT_PPTX} ({OUT_PPTX.stat().st_size:,} bytes, {len(prs.slides)} slides, NO speaker notes)")


if __name__ == "__main__":
    main()
