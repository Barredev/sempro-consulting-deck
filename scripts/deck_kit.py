"""Reusable python-pptx Consulting Sempro Deck Builder (Anti-AI-Slop).

Produces 100% editable 16:9 PowerPoint presentations modeled on ITB/UI/McKinsey
high-density consulting decks with persistent bottom breadcrumb navigation bars,
rich inline semantic markup, flat hairline cards, and high-DPI chart/icon slots.
"""
from __future__ import annotations

import math
import re
from pathlib import Path
from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.oxml.xmlchemy import OxmlElement
from pptx.oxml.ns import qn

SLIDE_W = 13.333
SLIDE_H = 7.500
MARGIN_X = 0.45
CONTENT_W = SLIDE_W - 2 * MARGIN_X
FONT_NAME = "Open Sans"
SERIF_FONT = "Poppins"

FONT_PRESETS: dict[str, dict[str, str]] = {
    "modern-geometric": {
        "font_display": "Poppins",
        "font_body": "Open Sans",
        "font_kpi": "Poppins",
    },
    "editorial-mckinsey": {
        "font_display": "Sitka Display",
        "font_body": "Open Sans",
        "font_kpi": "Sitka Display",
    },
    "bold-corporate": {
        "font_display": "Montserrat",
        "font_body": "Open Sans",
        "font_kpi": "Montserrat",
    },
}

THEMES: dict[str, dict[str, str]] = {
    "mckinsey-blue": {
        "canvas": "#FFFFFF",
        "dark_bg": "#0B1E3B",
        "dark_card": "#132E57",
        "dark_border": "#284B82",
        "primary": "#0B1E3B",
        "primary_soft": "#EFF6FF",
        "secondary": "#1D4ED8",
        "royal": "#1D4ED8",
        "mid_blue": "#2563EB",
        "sky": "#38BDF8",
        "accent": "#F59E0B",
        "accent_on_dark": "#FBBF24",
        "accent_soft": "#FEF3C7",
        "milestone": "#F59E0B",
        "alert": "#DC2626",
        "alert_soft": "#FEE2E2",
        "success": "#16A34A",
        "success_soft": "#DCFCE7",
        "text": "#1E293B",
        "muted": "#64748B",
        "border": "#CBD5E1",
        "surface": "#F8FAFC",
        "tab_bg": "#FFFFFF",
        "tab_active": "#0B1E3B",
    },
    "navy-gold": {
        "canvas": "#FFFFFF",
        "primary": "#0F2B5B",
        "primary_soft": "#EBF1F8",
        "secondary": "#2B6296",
        "accent": "#C89B3C",
        "accent_on_dark": "#E5B95C",
        "accent_soft": "#FBF4E4",
        "milestone": "#C89B3C",
        "alert": "#B91C1C",
        "alert_soft": "#FDECEC",
        "success": "#1B7A43",
        "success_soft": "#E9F7EF",
        "text": "#1E293B",
        "muted": "#64748B",
        "border": "#CBD5E1",
        "surface": "#F8FAFC",
        "tab_bg": "#F1F5F9",
        "tab_active": "#0F2B5B",
    },
    "emerald-navy": {
        "canvas": "#FFFFFF",
        "primary": "#0F2B5B",
        "primary_soft": "#EDF3F8",
        "secondary": "#1F6E5C",
        "accent": "#1B7A43",
        "accent_on_dark": "#6EE7B7",
        "accent_soft": "#E8F5EE",
        "milestone": "#C89B3C",
        "alert": "#B91C1C",
        "alert_soft": "#FDECEC",
        "success": "#15803D",
        "success_soft": "#DCFCE7",
        "text": "#1E293B",
        "muted": "#64748B",
        "border": "#CBD5E1",
        "surface": "#F8FAFC",
        "tab_bg": "#EBF5EE",
        "tab_active": "#1B7A43",
    },
}


def rgb(hex_str: str) -> RGBColor:
    h = hex_str.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def get_theme(
    name: str = "mckinsey-blue",
    font_preset: str = "modern-geometric",
    overrides: dict[str, str] | None = None,
) -> dict[str, str]:
    base = dict(THEMES.get(name, THEMES["mckinsey-blue"]))
    base.update(FONT_PRESETS.get(font_preset, FONT_PRESETS["modern-geometric"]))
    if overrides:
        base.update(overrides)
    return base


def new_presentation() -> Presentation:
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)
    return prs


def _blank_slide(prs: Presentation, theme: dict[str, str]):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = rgb(theme["canvas"])
    return slide


def disable_shadow(shape):
    """Strip PowerPoint default drop shadow so shapes look sharp and consulting-flat."""
    shape.shadow.inherit = False
    spPr = shape._element.spPr
    for tag in ("a:effectLst", "a:effectDag"):
        old = spPr.find(qn(tag))
        if old is not None:
            spPr.remove(old)
    spPr.append(OxmlElement("a:effectLst"))


def set_line_dash(shape, dash: str = "dash"):
    """Apply dashed stroke (e.g. 'dash', 'sysDot', 'dashDot') to shape outline."""
    ln = shape._element.spPr.find(qn("a:ln"))
    if ln is None:
        return
    old = ln.find(qn("a:prstDash"))
    if old is not None:
        ln.remove(old)
    el = OxmlElement("a:prstDash")
    el.set("val", dash)
    ln.append(el)


def add_rect(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    fill_color: str | None = None,
    line_color: str | None = None,
    line_pt: float = 0.75,
    rounded: bool = False,
    radius: float = 0.08,
    dash: str | None = None,
    shape_type=None,
):
    stype = shape_type or (MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE)
    sh = slide.shapes.add_shape(stype, Inches(x), Inches(y), Inches(w), Inches(h))
    if rounded and shape_type is None and len(sh.adjustments) > 0:
        sh.adjustments[0] = radius
    if fill_color:
        sh.fill.solid()
        sh.fill.fore_color.rgb = rgb(fill_color)
    else:
        sh.fill.background()
    if line_color and line_pt > 0:
        sh.line.color.rgb = rgb(line_color)
        sh.line.width = Pt(line_pt)
        if dash:
            set_line_dash(sh, dash)
    else:
        sh.line.fill.background()
    disable_shadow(sh)
    return sh


def add_line(
    slide,
    x1: float,
    y1: float,
    x2: float,
    y2: float,
    color: str = "#94A3B8",
    pt: float = 1.0,
    arrow_end: bool = False,
    arrow_start: bool = False,
    dash: str | None = None,
):
    conn = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2)
    )
    conn.line.color.rgb = rgb(color)
    conn.line.width = Pt(pt)
    disable_shadow(conn)
    ln = conn._element.spPr.find(qn("a:ln"))
    if ln is not None:
        if dash:
            el = OxmlElement("a:prstDash")
            el.set("val", dash)
            ln.append(el)
        if arrow_start:
            he = OxmlElement("a:headEnd")
            he.set("type", "triangle")
            he.set("w", "med")
            he.set("len", "med")
            ln.append(he)
        if arrow_end:
            te = OxmlElement("a:tailEnd")
            te.set("type", "triangle")
            te.set("w", "med")
            te.set("len", "med")
            ln.append(te)
    return conn


def add_textbox(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    margin_lr: float = 0.04,
    margin_tb: float = 0.02,
    anchor=MSO_ANCHOR.TOP,
):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = Inches(margin_lr)
    tf.margin_right = Inches(margin_lr)
    tf.margin_top = Inches(margin_tb)
    tf.margin_bottom = Inches(margin_tb)
    return tb, tf


# Rich inline markup parser: **bold primary**, !!bold alert!!, ++bold success++, ^^bold accent^^, *italic muted*
# Non-greedy inner matching so literal '+' / '!' / '-' inside phrases (e.g. "++UAV naik +0.23++") work cleanly.
_TOKEN_RE = re.compile(r"(\*\*.+?\*\*|!!.+?!!|\+\+.+?\+\+|\^\^.+?\^\^|(?<!\*)\*(?!\s)[^*\n]+?(?<!\s)\*(?!\*))")


def _strip_markup(text: str) -> str:
    return re.sub(r"(\*\*|!!|\+\+|\^\^|\*)", "", text)


def _add_picture_fit(slide, img_path: str | Path, x: float, y: float, max_w: float, max_h: float):
    """Place an image centered inside (x, y, max_w, max_h) preserving aspect ratio."""
    p = Path(img_path)
    if not p.exists():
        return None
    with Image.open(p) as im:
        iw, ih = im.size
    aspect = iw / max(ih, 1)
    if max_w / max(max_h, 0.01) > aspect:
        h = max_h
        w = h * aspect
    else:
        w = max_w
        h = w / aspect
    ox = x + (max_w - w) / 2.0
    oy = y + (max_h - h) / 2.0
    return slide.shapes.add_picture(str(p), Inches(ox), Inches(oy), width=Inches(w), height=Inches(h))


def warn_if_overflow(text: str, w_in: float, h_in: float, font_pt: float, label: str = "box", line_spacing: float = 1.15):
    plain = _strip_markup(text)
    if not plain.strip():
        return
    # Approximate Segoe UI average char width ~ 0.50 * font_pt / 72 in
    cpl = max(8, int((w_in - 0.08) / (font_pt * 0.51 / 72.0)))
    est_lines = 0
    for para in plain.split("\n"):
        if not para.strip():
            est_lines += 0.6
        else:
            est_lines += max(1, math.ceil(len(para) / cpl))
    line_h = font_pt * line_spacing * 1.18 / 72.0
    est_h = est_lines * line_h
    if est_h > h_in * 1.18:
        print(f"[OVERFLOW WARNING] {label}: est {est_h:.2f}\" > box {h_in:.2f}\" ({len(plain)} chars @ {font_pt}pt)")


def _is_light_hex(hex_str: str) -> bool:
    h = hex_str.lstrip("#")
    if len(h) != 6:
        return False
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    lum = (0.299 * r + 0.587 * g + 0.114 * b) / 255.0
    return lum > 0.60


def _set_run_spacing(run, spc_hundredths_pt: int):
    """Apply OpenXML character tracking (spc in 1/100 pt) on a run."""
    rPr = run._r.get_or_add_rPr()
    rPr.set("spc", str(int(spc_hundredths_pt)))


def add_rich_paragraph(
    tf,
    text: str,
    theme: dict[str, str],
    font_pt: float = 9.0,
    base_color: str | None = None,
    bold_base: bool = False,
    align=PP_ALIGN.LEFT,
    line_spacing: float = 1.16,
    space_after_pt: float = 0.0,
    space_before_pt: float = 0.0,
    first: bool = True,
    font_name: str | None = None,
    letter_spacing: int | None = None,
):
    """Write a paragraph supporting **primary**, !!alert!!, ++success++, ^^accent^^, *italic*."""
    p = tf.paragraphs[0] if first else tf.add_paragraph()
    p.alignment = align
    p.line_spacing = line_spacing
    p.space_after = Pt(space_after_pt)
    p.space_before = Pt(space_before_pt)
    default_col = base_color or theme["text"]
    on_dark = _is_light_hex(default_col)
    resolved_font = font_name or theme.get("font_body", FONT_NAME)
    if letter_spacing is None:
        # Tight sleek tracking on large display headings; airy tracking on tiny uppercase tags
        if font_pt >= 16.5:
            auto_spc = -25
        else:
            auto_spc = None
    else:
        auto_spc = letter_spacing

    parts = _TOKEN_RE.split(text)
    for part in parts:
        if not part:
            continue
        r = p.add_run()
        r.font.name = resolved_font
        r.font.size = Pt(font_pt)
        if auto_spc is not None:
            _set_run_spacing(r, auto_spc)
        if part.startswith("**") and part.endswith("**"):
            r.text = part[2:-2]
            r.font.bold = True
            r.font.color.rgb = rgb("#FFFFFF" if on_dark else theme["primary"])
        elif part.startswith("!!") and part.endswith("!!"):
            r.text = part[2:-2]
            r.font.bold = True
            r.font.color.rgb = rgb("#FCA5A5" if on_dark else theme["alert"])
        elif part.startswith("++") and part.endswith("++"):
            r.text = part[2:-2]
            r.font.bold = True
            r.font.color.rgb = rgb("#86EFAC" if on_dark else theme["success"])
        elif part.startswith("^^") and part.endswith("^^"):
            r.text = part[2:-2]
            r.font.bold = True
            r.font.color.rgb = rgb("#FDE68A" if on_dark else theme["accent"])
        elif part.startswith("*") and part.endswith("*"):
            r.text = part[1:-1]
            r.font.italic = True
            r.font.color.rgb = rgb("#CBD5E1" if on_dark else theme["muted"])
        else:
            r.text = part
            r.font.bold = bold_base
            r.font.color.rgb = rgb(default_col)
    return p


def set_shape_text(
    shape,
    text: str,
    theme: dict[str, str],
    font_pt: float = 9.0,
    color: str = "#FFFFFF",
    bold: bool = False,
    align=PP_ALIGN.CENTER,
    anchor=MSO_ANCHOR.MIDDLE,
    margin_lr: float = 0.06,
    margin_tb: float = 0.03,
    line_spacing: float = 1.12,
):
    tf = shape.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = Inches(margin_lr)
    tf.margin_right = Inches(margin_lr)
    tf.margin_top = Inches(margin_tb)
    tf.margin_bottom = Inches(margin_tb)
    add_rich_paragraph(
        tf, text, theme, font_pt=font_pt, base_color=color,
        bold_base=bold, align=align, line_spacing=line_spacing, first=True
    )


def add_chrome(
    slide,
    title: str,
    tabs: list[str],
    active_tab: str,
    page_label: str,
    theme: dict[str, str],
    logo_labels: tuple[str, str] = ("PRODI / LAB", "INSTITUSI"),
    logo_paths: tuple[str | None, str | None] = (None, None),
    footer_source: str | None = None,
    section_kicker: str | None = None,
):
    """Add consulting-grade persistent chrome: top bar, title rule, dual logos, breadcrumb bar."""
    # Top accent stripe
    add_rect(slide, 0, 0, SLIDE_W * 0.78, 0.065, fill_color=theme["primary"])
    add_rect(slide, SLIDE_W * 0.78, 0, SLIDE_W * 0.22, 0.065, fill_color=theme["accent"])

    # Left vertical title bar
    add_rect(slide, MARGIN_X, 0.21, 0.085, 0.45, fill_color=theme["primary"])

    # Optional micro section kicker above title
    if section_kicker:
        _, ktf = add_textbox(slide, 0.62, 0.11, 9.2, 0.18, margin_lr=0, margin_tb=0)
        add_rich_paragraph(ktf, section_kicker.upper(), theme, font_pt=6.8, base_color=theme["accent"], bold_base=True, first=True)
        title_y = 0.25
        title_h = 0.43
        t_pt = 16.5 if len(title) > 54 else 18.0
    else:
        title_y = 0.18
        title_h = 0.50
        t_pt = 17.0 if len(title) > 54 else 19.0

    _, ttf = add_textbox(slide, 0.62, title_y, 9.85, title_h, margin_lr=0, margin_tb=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(ttf, title, theme, font_pt=t_pt, base_color=theme["primary"], bold_base=True, first=True)

    # Top-right dual logo badges
    lx1, lx2, lw, lh, ly = 10.64, 11.82, 1.06, 0.44, 0.20
    for idx, (lx, label, img_p) in enumerate([(lx1, logo_labels[0], logo_paths[0]), (lx2, logo_labels[1], logo_paths[1])]):
        if img_p and Path(img_p).exists():
            slide.shapes.add_picture(img_p, Inches(lx), Inches(ly), height=Inches(lh))
        else:
            pill = add_rect(slide, lx, ly, lw, lh, fill_color=theme["surface"], line_color=theme["border"], line_pt=0.75, rounded=True, radius=0.14)
            set_shape_text(pill, label, theme, font_pt=6.8, color=theme["primary"], bold=True, margin_lr=0.04)
        if idx == 0:
            add_line(slide, lx1 + lw + 0.06, ly + 0.06, lx1 + lw + 0.06, ly + lh - 0.06, color=theme["border"], pt=0.9)

    # Dual horizontal header rule
    add_rect(slide, MARGIN_X, 0.76, CONTENT_W, 0.042, fill_color=theme["primary"])
    add_rect(slide, MARGIN_X, 0.818, CONTENT_W, 0.015, fill_color=theme["accent"])

    # Footer source line above breadcrumb
    if footer_source:
        _, ftf = add_textbox(slide, MARGIN_X, 6.62, CONTENT_W, 0.22, margin_lr=0, margin_tb=0, anchor=MSO_ANCHOR.MIDDLE)
        add_rich_paragraph(ftf, footer_source, theme, font_pt=6.9, base_color=theme["muted"], first=True)

    # Bottom hairline divider + persistent breadcrumb strip
    add_line(slide, MARGIN_X, 6.86, SLIDE_W - MARGIN_X, 6.86, color=theme["border"], pt=0.8)
    bar_y, bar_h = 6.95, 0.34
    page_w = 1.02
    gap = 0.14
    avail_w = CONTENT_W - page_w - 0.25
    n_tabs = max(len(tabs), 1)
    tab_w = (avail_w - gap * (n_tabs - 1)) / n_tabs

    for i, tab in enumerate(tabs):
        tx = MARGIN_X + i * (tab_w + gap)
        is_active = tab.strip().lower() == active_tab.strip().lower()
        fill_c = theme["tab_active"] if is_active else theme["tab_bg"]
        line_c = theme["tab_active"] if is_active else theme["border"]
        txt_c = "#FFFFFF" if is_active else theme["muted"]
        sh = add_rect(slide, tx, bar_y, tab_w, bar_h, fill_color=fill_c, line_color=line_c, line_pt=0.75, rounded=True, radius=0.28)
        set_shape_text(sh, tab, theme, font_pt=8.2, color=txt_c, bold=True, margin_lr=0.05)

    # Page pill right-aligned
    pg = add_rect(slide, SLIDE_W - MARGIN_X - page_w, bar_y, page_w, bar_h, fill_color=theme["accent_soft"], line_color=theme["accent"], line_pt=1.0, rounded=True, radius=0.28)
    set_shape_text(pg, page_label, theme, font_pt=8.2, color=theme["primary"], bold=True, margin_lr=0.04)


# ---------------------------------------------------------------------------
# 10 MODULAR LAYOUT BUILDERS
# ---------------------------------------------------------------------------

def build_cover_sempro(
    prs: Presentation,
    theme: dict[str, str],
    kicker: str,
    title: str,
    subtitle: str,
    metadata: list[tuple[str, str]],
    institution: str,
    logo_paths: tuple[str | None, str | None] = (None, None),
    tagline_items: list[str] | None = None,
):
    """Layout 1: Asymmetric consulting Sempro cover (navy architectural left + crisp white canvas)."""
    slide = _blank_slide(prs, theme)
    # Architectural left panel
    add_rect(slide, 0, 0, 0.34, SLIDE_H, fill_color=theme["accent"])
    add_rect(slide, 0.34, 0, 3.86, SLIDE_H, fill_color=theme["primary"])

    # Geometric subtle accent lines inside dark panel (minimalist consulting motif)
    add_rect(slide, 0.72, 0.78, 1.15, 0.06, fill_color=theme["accent"])
    _, itf = add_textbox(slide, 0.72, 0.96, 3.10, 1.05, margin_lr=0)
    add_rich_paragraph(itf, institution, theme, font_pt=11.0, base_color="#FFFFFF", bold_base=True, line_spacing=1.28, first=True)

    # Decorative structured roadmap pills on left panel
    items = tagline_items or ["01  Pendahuluan & Gap", "02  Tinjauan Pustaka", "03  Metodologi Riset", "04  Data Awal & Validasi", "05  Jadwal & Luaran"]
    sy = 3.05
    _, rlbl = add_textbox(slide, 0.72, sy - 0.34, 3.0, 0.25, margin_lr=0)
    add_rich_paragraph(rlbl, "STRUKTUR PRESENTASI", theme, font_pt=7.8, base_color=theme.get("accent_on_dark", theme["accent"]), bold_base=True, first=True)
    for it in items:
        add_rect(slide, 0.72, sy, 3.05, 0.012, fill_color="#3B5B8C")
        _, ptf = add_textbox(slide, 0.72, sy + 0.07, 3.05, 0.36, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
        add_rich_paragraph(ptf, it, theme, font_pt=9.5, base_color="#E2E8F0", bold_base=False, first=True)
        sy += 0.50
    add_rect(slide, 0.72, sy, 3.05, 0.012, fill_color="#3B5B8C")

    # Right panel top header & logos
    if logo_paths[0] and Path(logo_paths[0]).exists():
        slide.shapes.add_picture(logo_paths[0], Inches(10.55), Inches(0.55), height=Inches(0.58))
    if logo_paths[1] and Path(logo_paths[1]).exists():
        slide.shapes.add_picture(logo_paths[1], Inches(11.65), Inches(0.55), height=Inches(0.58))

    # Right panel kicker pill
    kp = add_rect(slide, 4.78, 1.38, 3.10, 0.34, fill_color=theme["accent_soft"], line_color=theme["accent"], line_pt=1.0, rounded=True, radius=0.35)
    set_shape_text(kp, kicker.upper(), theme, font_pt=8.4, color=theme["primary"], bold=True)

    # Main Title
    t_pt = 24.5 if len(title) > 95 else (27.0 if len(title) > 70 else 30.0)
    _, ttf = add_textbox(slide, 4.78, 1.94, 7.85, 2.25, margin_lr=0)
    add_rich_paragraph(ttf, title, theme, font_pt=t_pt, base_color=theme["primary"], bold_base=True, line_spacing=1.18, first=True)

    # Accent divider
    add_rect(slide, 4.78, 4.24, 1.55, 0.065, fill_color=theme["accent"])
    add_rect(slide, 6.42, 4.265, 6.20, 0.02, fill_color=theme["border"])

    # Subtitle
    _, stf = add_textbox(slide, 4.78, 4.42, 7.80, 0.88, margin_lr=0)
    add_rich_paragraph(stf, subtitle, theme, font_pt=11.0, base_color=theme["muted"], line_spacing=1.28, first=True)

    # Structured 2-column Metadata Grid
    mx, my, mw = 4.78, 5.48, 7.85
    add_rect(slide, mx, my, mw, 1.48, fill_color=theme["surface"], line_color=theme["border"], line_pt=0.85, rounded=True, radius=0.06)
    col_w = mw / 2.0
    for idx, (k, v) in enumerate(metadata[:4]):
        cx = mx + 0.24 + (idx % 2) * (col_w - 0.04)
        cy = my + 0.16 + (idx // 2) * 0.65
        _, ktf = add_textbox(slide, cx, cy, col_w - 0.42, 0.20, margin_lr=0)
        add_rich_paragraph(ktf, k.upper(), theme, font_pt=7.2, base_color=theme["accent"], bold_base=True, first=True)
        _, vtf = add_textbox(slide, cx, cy + 0.20, col_w - 0.42, 0.36, margin_lr=0)
        add_rich_paragraph(vtf, v, theme, font_pt=9.6, base_color=theme["primary"], bold_base=True, first=True)
    # Subtle center divider inside metadata card
    add_line(slide, mx + col_w, my + 0.18, mx + col_w, my + 1.30, color=theme["border"], pt=0.75)

    # Bottom right strip
    add_rect(slide, 4.20, SLIDE_H - 0.10, SLIDE_W - 4.20, 0.10, fill_color=theme["primary"])
    return slide


def build_context_split_kpi(
    prs: Presentation,
    theme: dict[str, str],
    title: str,
    tabs: list[str],
    active_tab: str,
    page_label: str,
    left_lead: str,
    chart_path: str,
    hero_kpi_value: str,
    hero_kpi_title: str,
    hero_kpi_sub: str,
    hero_source: str,
    cards_header: str,
    icon_cards: list[dict],
    cards_source: str,
    right_lead: str,
    threat_kpi_big: str,
    threat_kpi_unit: str,
    threat_kpi_desc: str,
    threat_source: str,
    factors: list[str],
    focal_factor_idx: int,
    effort_label: str,
    effort_lines: list[str],
    effort_source: str,
    logo_labels: tuple[str, str] = ("PRODI / LAB", "INSTITUSI"),
    logo_paths: tuple[str | None, str | None] = (None, None),
    section_kicker: str = "Bab 1 · Pendahuluan",
):
    """Layout 2: Directly modeled on Slide 1 (LATAR BELAKANG) — Split Context + KPI + Risk Branch."""
    slide = _blank_slide(prs, theme)
    add_chrome(slide, title, tabs, active_tab, page_label, theme, logo_labels=logo_labels, logo_paths=logo_paths, section_kicker=section_kicker)

    # Vertical hairline divider between halves
    mid_x = 6.72
    add_line(slide, mid_x, 1.05, mid_x, 6.66, color=theme["border"], pt=0.95)

    # -------- LEFT HALF (Situation & Scale) --------
    lx, lw = MARGIN_X, 6.02
    warn_if_overflow(left_lead, lw, 0.88, 9.5, "split_kpi.left_lead")
    _, ltf = add_textbox(slide, lx, 1.02, lw, 0.88, margin_lr=0.02)
    add_rich_paragraph(ltf, left_lead, theme, font_pt=9.6, line_spacing=1.22, first=True)

    # Mini bar chart (left) + Hero KPI callout (right)
    if chart_path and Path(chart_path).exists():
        slide.shapes.add_picture(chart_path, Inches(lx), Inches(1.98), width=Inches(3.25))

    hx, hw = lx + 3.40, 2.60
    add_rect(slide, hx, 2.02, hw, 2.18, fill_color=theme["surface"], line_color=theme["border"], line_pt=0.75)
    add_rect(slide, hx, 2.02, hw, 0.06, fill_color=theme["accent"])
    _, htf = add_textbox(slide, hx + 0.14, 2.14, hw - 0.28, 1.96, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(htf, hero_kpi_value, theme, font_pt=30.0, base_color=theme["primary"], bold_base=True, align=PP_ALIGN.CENTER, space_after_pt=2, first=True)
    add_rich_paragraph(htf, hero_kpi_title, theme, font_pt=12.5, base_color=theme["accent"], bold_base=True, align=PP_ALIGN.CENTER, space_after_pt=4, first=False)
    add_rich_paragraph(htf, hero_kpi_sub, theme, font_pt=9.4, base_color=theme["text"], align=PP_ALIGN.CENTER, line_spacing=1.18, first=False)
    add_rich_paragraph(htf, f"*{hero_source}*", theme, font_pt=7.0, base_color=theme["muted"], align=PP_ALIGN.CENTER, space_before_pt=5, first=False)

    # Dark navy pill banner
    pill = add_rect(slide, lx + 0.48, 4.46, lw - 0.96, 0.40, fill_color=theme["primary"], rounded=True, radius=0.45)
    set_shape_text(pill, cards_header, theme, font_pt=10.5, color="#FFFFFF", bold=True)

    # 3 Icon-stat cards
    cw = (lw - 0.28) / 3.0
    cy, ch = 5.02, 1.24
    for i, card in enumerate(icon_cards[:3]):
        cx = lx + i * (cw + 0.14)
        add_rect(slide, cx, cy, cw, ch, fill_color="#FFFFFF", line_color=theme["border"], line_pt=0.85)
        add_rect(slide, cx, cy, 0.06, ch, fill_color=theme["primary"] if i != 1 else theme["accent"])
        ip = card.get("icon_path")
        if ip and Path(ip).exists():
            slide.shapes.add_picture(ip, Inches(cx + 0.13), Inches(cy + 0.30), width=Inches(0.54))
        _, ctf = add_textbox(slide, cx + 0.72, cy + 0.16, cw - 0.80, ch - 0.26, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
        add_rich_paragraph(ctf, card["value"], theme, font_pt=14.5, base_color=theme["primary"], bold_base=True, space_after_pt=2, first=True)
        add_rich_paragraph(ctf, card["label"], theme, font_pt=8.2, base_color=theme["muted"], line_spacing=1.15, first=False)

    _, csrc = add_textbox(slide, lx, 6.32, lw, 0.24, margin_lr=0)
    add_rich_paragraph(csrc, f"*{cards_source}*", theme, font_pt=7.2, base_color=theme["muted"], align=PP_ALIGN.CENTER, first=True)

    # -------- RIGHT HALF (Complication, Risk Branch & Dashed Callout) --------
    rx, rw = mid_x + 0.26, SLIDE_W - MARGIN_X - (mid_x + 0.26)
    _, rtf = add_textbox(slide, rx, 1.02, rw, 0.62, margin_lr=0.02, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(rtf, right_lead, theme, font_pt=10.2, base_color=theme["text"], line_spacing=1.2, first=True)
    add_line(slide, rx, 1.66, rx + rw, 1.66, color=theme["alert"], pt=1.2)

    # Left dark KPI badge on right half
    bx, by, bw, bh = rx, 1.98, 2.08, 1.62
    add_rect(slide, bx, by, bw, bh, fill_color=theme["primary"], rounded=True, radius=0.08)
    _, btf = add_textbox(slide, bx + 0.12, by + 0.14, bw - 0.24, bh - 0.24, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(btf, threat_kpi_big, theme, font_pt=26.0, base_color="#FFFFFF", bold_base=True, align=PP_ALIGN.CENTER, first=True)
    add_rich_paragraph(btf, threat_kpi_unit, theme, font_pt=11.0, base_color=theme.get("accent_on_dark", theme["accent"]), bold_base=True, align=PP_ALIGN.CENTER, space_after_pt=4, first=False)
    add_rich_paragraph(btf, threat_kpi_desc, theme, font_pt=7.6, base_color="#E2E8F0", align=PP_ALIGN.CENTER, line_spacing=1.14, first=False)
    _, tsrc = add_textbox(slide, bx, by + bh + 0.05, bw, 0.24, margin_lr=0)
    add_rich_paragraph(tsrc, f"*{threat_source}*", theme, font_pt=6.8, base_color=theme["muted"], align=PP_ALIGN.CENTER, first=True)

    # Branching connector spine to 4 stacked factor pills
    fx, fw, fh, fgap = rx + 2.48, rw - 2.48, 0.42, 0.12
    f_start_y = 1.84
    spine_x = bx + bw + 0.20
    add_line(slide, bx + bw, by + bh / 2.0, spine_x, by + bh / 2.0, color=theme["muted"], pt=1.1)
    first_cy = f_start_y + fh / 2.0
    last_cy = f_start_y + (len(factors) - 1) * (fh + fgap) + fh / 2.0
    add_line(slide, spine_x, first_cy, spine_x, last_cy, color=theme["muted"], pt=1.1)

    for i, fac in enumerate(factors[:4]):
        fy = f_start_y + i * (fh + fgap)
        is_focal = i == focal_factor_idx
        add_line(slide, spine_x, fy + fh / 2.0, fx, fy + fh / 2.0, color=theme["alert"] if is_focal else theme["muted"], pt=1.2 if is_focal else 0.9, arrow_end=True)
        pill_f = add_rect(
            slide, fx, fy, fw, fh,
            fill_color=theme["alert_soft"] if is_focal else theme["surface"],
            line_color=theme["alert"] if is_focal else theme["border"],
            line_pt=1.5 if is_focal else 0.8,
            rounded=True, radius=0.18,
        )
        set_shape_text(pill_f, fac, theme, font_pt=9.0, color=theme["alert"] if is_focal else theme["text"], bold=is_focal, align=PP_ALIGN.LEFT, margin_lr=0.16)

    # Downward wide triangle divider + effort label
    tri_y = 4.02
    tri = add_rect(slide, rx + 0.35, tri_y, rw - 0.70, 0.28, fill_color=theme["primary_soft"], line_color=None, shape_type=MSO_SHAPE.ISOSCELES_TRIANGLE)
    tri.rotation = 180
    _, elbl = add_textbox(slide, rx, tri_y + 0.29, rw, 0.24, margin_lr=0)
    add_rich_paragraph(elbl, effort_label.upper(), theme, font_pt=8.4, base_color=theme["primary"], bold_base=True, align=PP_ALIGN.CENTER, first=True)

    # Dashed red callout box + floating '!' badge
    dx, dy, dw, dh = rx + 0.08, 4.66, rw - 0.20, 1.72
    add_rect(slide, dx, dy, dw, dh, fill_color="#FFFFFF", line_color=theme["alert"], line_pt=1.35, rounded=True, radius=0.10, dash="dash")
    _, dtf = add_textbox(slide, dx + 0.22, dy + 0.14, dw - 0.44, dh - 0.24, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    sizes = [8.8, 9.8, 12.2, 9.4, 8.6]
    for i, line_txt in enumerate(effort_lines[:5]):
        sz = sizes[min(i, len(sizes) - 1)]
        add_rich_paragraph(
            dtf, line_txt, theme,
            font_pt=sz, base_color=theme["primary"] if i == 2 else theme["text"],
            bold_base=(i == 2), align=PP_ALIGN.CENTER, space_after_pt=2.5, first=(i == 0),
        )
    # Floating crimson '!' circle
    bang = add_rect(slide, dx + dw - 0.24, dy - 0.20, 0.44, 0.44, fill_color=theme["alert"], line_color="#FFFFFF", line_pt=2.0, shape_type=MSO_SHAPE.OVAL)
    set_shape_text(bang, "!", theme, font_pt=17.0, color="#FFFFFF", bold=True, margin_lr=0, margin_tb=0)

    _, esrc = add_textbox(slide, dx, dy + dh + 0.04, dw, 0.20, margin_lr=0)
    add_rich_paragraph(esrc, f"*{effort_source}*", theme, font_pt=6.8, base_color=theme["muted"], align=PP_ALIGN.CENTER, first=True)
    return slide


def build_context_pyramid_objective(
    prs: Presentation,
    theme: dict[str, str],
    title: str,
    tabs: list[str],
    active_tab: str,
    page_label: str,
    entity_badge: str,
    entity_title: str,
    entity_desc: str,
    flow_steps: list[str],
    flow_pills: list[str],
    pyramid_tiers: list[dict],
    target_banner_text: str,
    target_banner_num: str,
    source_note: str,
    logo_labels: tuple[str, str] = ("PRODI / LAB", "INSTITUSI"),
    logo_paths: tuple[str | None, str | None] = (None, None),
    section_kicker: str = "Bab 1 · Objektif & Landasan",
):
    """Layout 3: Directly modeled on Slide 2 (OBJECTIVE) — Flow Overview + 4-Tier Pyramid + Target Banner."""
    slide = _blank_slide(prs, theme)
    add_chrome(slide, title, tabs, active_tab, page_label, theme, logo_labels=logo_labels, logo_paths=logo_paths, footer_source=source_note, section_kicker=section_kicker)

    mid_x = 5.65
    add_line(slide, mid_x, 1.04, mid_x, 6.50, color=theme["border"], pt=0.95)

    # -------- LEFT HALF: Entity Scope + Downward Flow --------
    lx, lw = MARGIN_X, mid_x - MARGIN_X - 0.22
    add_rect(slide, lx, 1.04, lw, 1.54, fill_color=theme["surface"], line_color=theme["border"], line_pt=0.85)
    add_rect(slide, lx, 1.04, lw, 0.06, fill_color=theme["primary"])
    eb = add_rect(slide, lx + 0.20, 1.22, 1.85, 0.28, fill_color=theme["accent_soft"], line_color=theme["accent"], line_pt=0.8, rounded=True, radius=0.30)
    set_shape_text(eb, entity_badge.upper(), theme, font_pt=7.2, color=theme["primary"], bold=True)
    _, etf = add_textbox(slide, lx + 0.20, 1.58, lw - 0.40, 0.88, margin_lr=0)
    add_rich_paragraph(etf, entity_title, theme, font_pt=12.5, base_color=theme["primary"], bold_base=True, space_after_pt=3, first=True)
    add_rich_paragraph(etf, entity_desc, theme, font_pt=8.8, base_color=theme["text"], line_spacing=1.22, first=False)

    # Downward commitment process flow
    fy = 2.82
    flow_colors = [theme["accent_soft"], theme["primary_soft"], theme["success_soft"]]
    flow_borders = [theme["accent"], theme["primary"], theme["success"]]
    step_h = 0.68
    gap_y = 0.30
    for i, step in enumerate(flow_steps[:3]):
        sh = add_rect(slide, lx + 0.16, fy, lw - 0.32, step_h, fill_color=flow_colors[i], line_color=flow_borders[i], line_pt=1.0, rounded=True, radius=0.08)
        set_shape_text(sh, step, theme, font_pt=9.2, color=theme["text"], bold=False, align=PP_ALIGN.CENTER, margin_lr=0.18)
        if i < len(flow_steps[:3]) - 1:
            add_line(slide, lx + lw / 2, fy + step_h, lx + lw / 2, fy + step_h + gap_y, color=theme["primary"], pt=1.35, arrow_end=True)
        else:
            add_line(slide, lx + lw / 2, fy + step_h, lx + lw / 2, fy + step_h + 0.20, color=theme["primary"], pt=1.35)
        fy += step_h + gap_y

    # Branch to 3 action pills at bottom with crisp vertical arrows above pills
    py = 5.90
    npills = max(len(flow_pills[:4]), 1)
    pgap = 0.14
    pw = (lw - pgap * (npills - 1)) / npills
    branch_y = fy - gap_y + 0.20
    first_px = lx + pw / 2
    last_px = lx + (npills - 1) * (pw + pgap) + pw / 2
    add_line(slide, first_px, branch_y, last_px, branch_y, color=theme["primary"], pt=1.15)
    for i, pl in enumerate(flow_pills[:4]):
        px = lx + i * (pw + pgap)
        add_line(slide, px + pw / 2, branch_y, px + pw / 2, py, color=theme["primary"], pt=1.15, arrow_end=True)
        box = add_rect(slide, px, py, pw, 0.48, fill_color=theme["primary"], rounded=True, radius=0.18)
        set_shape_text(box, pl, theme, font_pt=8.4, color="#FFFFFF", bold=True)

    # -------- RIGHT HALF: 4-Tier Geometric Pyramid + Aligned Descriptions --------
    rx = mid_x + 0.28
    pyr_cx = rx + 1.56
    base_w = 3.04
    tier_h = 0.90
    tier_gap = 0.08
    py_top = 1.12
    tier_colors = [theme["primary"], theme["secondary"], theme["primary_soft"], theme["accent_soft"]]
    tier_text_c = ["#FFFFFF", "#FFFFFF", theme["primary"], theme["primary"]]
    tier_borders = [theme["primary"], theme["secondary"], theme["primary"], theme["accent"]]

    n_tiers = min(len(pyramid_tiers), 4)
    for i in range(n_tiers):
        tier = pyramid_tiers[i]
        y_t = py_top + i * (tier_h + tier_gap)
        # Trapezoid widths expanding top to bottom
        frac_top = i / n_tiers
        frac_bot = (i + 1) / n_tiers
        w_top = base_w * (0.28 + 0.72 * frac_top) if i > 0 else 0.0
        w_bot = base_w * (0.28 + 0.72 * frac_bot)
        x_tier = pyr_cx - w_bot / 2.0

        if i == 0:
            sh = add_rect(slide, x_tier, y_t, w_bot, tier_h, fill_color=tier_colors[0], line_color=tier_borders[0], line_pt=0.9, shape_type=MSO_SHAPE.ISOSCELES_TRIANGLE)
            _, ttf = add_textbox(slide, x_tier + 0.08, y_t + 0.34, w_bot - 0.16, 0.50, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
            add_rich_paragraph(ttf, tier["label"], theme, font_pt=8.8, base_color=tier_text_c[0], bold_base=True, align=PP_ALIGN.CENTER, first=True)
        else:
            sh = add_rect(slide, x_tier, y_t, w_bot, tier_h, fill_color=tier_colors[i], line_color=tier_borders[i], line_pt=1.0, shape_type=MSO_SHAPE.TRAPEZOID)
            if len(sh.adjustments) > 0:
                inset = max(0.04, min(0.35, (w_bot - w_top) / (2.0 * w_bot)))
                sh.adjustments[0] = inset
            set_shape_text(sh, tier["label"], theme, font_pt=8.8, color=tier_text_c[i], bold=True, line_spacing=1.12, margin_lr=0.14)

        # Connector & right-hand description card
        desc_x = pyr_cx + base_w / 2.0 + 0.22
        desc_w = SLIDE_W - MARGIN_X - desc_x
        conn_start_x = pyr_cx + (w_top + w_bot) / 4.0 + 0.04
        add_line(slide, conn_start_x, y_t + tier_h / 2.0, desc_x, y_t + tier_h / 2.0, color=tier_borders[i], pt=1.0, arrow_end=True)
        add_rect(slide, desc_x, y_t + 0.06, desc_w, tier_h - 0.12, fill_color=theme["surface"], line_color=theme["border"], line_pt=0.75)
        add_rect(slide, desc_x, y_t + 0.06, 0.06, tier_h - 0.12, fill_color=tier_borders[i])
        _, dtf = add_textbox(slide, desc_x + 0.16, y_t + 0.10, desc_w - 0.26, tier_h - 0.20, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
        add_rich_paragraph(dtf, tier["desc"], theme, font_pt=8.3, base_color=theme["text"], line_spacing=1.16, first=True)

    # Bottom dark navy chevron target banner with big numerical callout
    by, bh = 5.42, 0.90
    bw = SLIDE_W - MARGIN_X - rx
    chev = add_rect(slide, rx, by, bw, bh, fill_color=theme["primary"], shape_type=MSO_SHAPE.PENTAGON)
    if len(chev.adjustments) > 0:
        chev.adjustments[0] = 0.08
    add_rect(slide, rx, by, 0.08, bh, fill_color=theme["accent"])
    _, btxt = add_textbox(slide, rx + 0.24, by + 0.08, bw - 2.20, bh - 0.16, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(btxt, target_banner_text, theme, font_pt=9.8, base_color="#FFFFFF", line_spacing=1.2, first=True)
    _, bnum = add_textbox(slide, rx + bw - 2.02, by + 0.06, 1.56, bh - 0.12, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(bnum, target_banner_num, theme, font_pt=24.0, base_color=theme.get("accent_on_dark", theme["accent"]), bold_base=True, align=PP_ALIGN.CENTER, first=True)
    return slide


def build_gap_analysis_matrix(
    prs: Presentation,
    theme: dict[str, str],
    title: str,
    tabs: list[str],
    active_tab: str,
    page_label: str,
    lead_note: str,
    complication_cards: list[str],
    problem_cards: list[str],
    root_cause_cards: list[str],
    research_questions: list[str],
    gap_label: str = "Gap Analysis",
    col_headers: tuple[str, str, str, str] = ("Komplikasi", "Permasalahan", "Akar Penyebab", "Rumusan Masalah"),
    logo_labels: tuple[str, str] = ("PRODI / LAB", "INSTITUSI"),
    logo_paths: tuple[str | None, str | None] = (None, None),
    section_kicker: str = "Bab 1 · Sintesis Konseptual",
):
    """Layout 4: Directly modeled on Slide 3 (SINTESIS KONSEPTUAL) — 4-Column Gap Analysis Matrix."""
    slide = _blank_slide(prs, theme)
    add_chrome(slide, title, tabs, active_tab, page_label, theme, logo_labels=logo_labels, logo_paths=logo_paths, section_kicker=section_kicker)

    # Compact lead line
    _, ltf = add_textbox(slide, MARGIN_X, 0.96, CONTENT_W, 0.34, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(ltf, lead_note, theme, font_pt=9.2, base_color=theme["text"], first=True)

    # Column X/W geometry with rotated crimson 'Gap Analysis' strip between col 2 & 3
    c1_x, c1_w = MARGIN_X, 2.48
    c2_x, c2_w = 3.16, 2.52
    div_x, div_w = 5.83, 0.34
    c3_x, c3_w = 6.32, 2.52
    c4_x, c4_w = 9.10, SLIDE_W - MARGIN_X - 9.10

    hy, hh = 1.40, 0.42
    header_styles = [
        (c1_x, c1_w, col_headers[0], theme["primary"]),
        (c2_x, c2_w, col_headers[1], theme["secondary"]),
        (c3_x, c3_w, col_headers[2], theme["primary"]),
        (c4_x, c4_w, col_headers[3], theme["alert"]),
    ]
    for hx, hw, htxt, hcol in header_styles:
        hdr = add_rect(slide, hx, hy, hw, hh, fill_color=hcol, rounded=True, radius=0.14)
        set_shape_text(hdr, htxt, theme, font_pt=10.2, color="#FFFFFF", bold=True)

    # Horizontal arrows between headers
    add_line(slide, c1_x + c1_w, hy + hh / 2, c2_x, hy + hh / 2, color=theme["primary"], pt=1.3, arrow_end=True)
    add_line(slide, c3_x + c3_w, hy + hh / 2, c4_x, hy + hh / 2, color=theme["alert"], pt=1.4, arrow_end=True)

    body_y = 1.98
    body_h = 4.62

    def _draw_stack(x, w, items, fill_c, border_c, text_c="#1E293B", bold_items=False, rounded_r=0.07, line_pt=0.9, solid_card=False):
        n = max(len(items), 1)
        gap = 0.16
        ch = (body_h - gap * (n - 1)) / n
        for i, txt in enumerate(items):
            cy = body_y + i * (ch + gap)
            warn_if_overflow(txt, w - 0.14, ch - 0.10, 8.7, f"gap_col_{txt[:12]}")
            add_rect(slide, x, cy, w, ch, fill_color=fill_c, line_color=border_c, line_pt=line_pt, rounded=solid_card, radius=rounded_r)
            if not solid_card:
                add_rect(slide, x, cy, 0.06, ch, fill_color=border_c)
            _, tf = add_textbox(slide, x + 0.14, cy + 0.08, w - 0.24, ch - 0.16, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
            if solid_card:
                # Subtle RQ numbering badge
                add_rich_paragraph(tf, f"RQ {i + 1}", theme, font_pt=7.2, base_color="#FECACA", bold_base=True, space_after_pt=2, first=True)
                add_rich_paragraph(tf, txt, theme, font_pt=8.9, base_color=text_c, bold_base=True, line_spacing=1.18, first=False)
            else:
                add_rich_paragraph(tf, txt, theme, font_pt=8.6, base_color=text_c, bold_base=bold_items, line_spacing=1.19, first=True)

    _draw_stack(c1_x, c1_w, complication_cards, theme["surface"], theme["primary"])
    _draw_stack(c2_x, c2_w, problem_cards, theme["primary_soft"], theme["secondary"])
    _draw_stack(c3_x, c3_w, root_cause_cards, theme["surface"], theme["primary"])
    _draw_stack(c4_x, c4_w, research_questions, theme["alert"], theme["alert"], text_c="#FFFFFF", rounded_r=0.09, line_pt=0, solid_card=True)

    # Vertical dashed crimson divider + rotated 'Gap Analysis' strip
    add_rect(slide, div_x, hy, div_w, hy + body_h - hy + 0.58, fill_color=theme["alert_soft"], line_color=theme["alert"], line_pt=1.2, rounded=True, radius=0.06, dash="dash")
    # Rotated text label centered inside divider
    rot_w, rot_h = 2.60, 0.30
    rot_tb, rot_tf = add_textbox(slide, div_x + div_w / 2 - rot_w / 2, body_y + body_h / 2 - rot_h / 2, rot_w, rot_h, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(rot_tf, gap_label.upper(), theme, font_pt=9.2, base_color=theme["alert"], bold_base=True, align=PP_ALIGN.CENTER, first=True)
    rot_tb.rotation = 270
    return slide


def build_state_of_the_art_matrix(
    prs: Presentation,
    theme: dict[str, str],
    title: str,
    tabs: list[str],
    active_tab: str,
    page_label: str,
    action_takeaway: str,
    columns: list[str],
    rows: list[list[str]],
    col_widths: list[float],
    highlight_last_row: bool = True,
    source_note: str = "",
    logo_labels: tuple[str, str] = ("PRODI / LAB", "INSTITUSI"),
    logo_paths: tuple[str | None, str | None] = (None, None),
    section_kicker: str = "Bab 2 · Tinjauan Pustaka",
):
    """Layout 5: Consulting State of the Art comparison matrix with highlighted 'Penelitian Ini' row."""
    slide = _blank_slide(prs, theme)
    add_chrome(slide, title, tabs, active_tab, page_label, theme, logo_labels=logo_labels, logo_paths=logo_paths, footer_source=source_note, section_kicker=section_kicker)

    # Top takeaway banner
    add_rect(slide, MARGIN_X, 0.98, CONTENT_W, 0.56, fill_color=theme["primary_soft"], line_color=theme["primary"], line_pt=0.85)
    add_rect(slide, MARGIN_X, 0.98, 0.08, 0.56, fill_color=theme["accent"])
    _, ttf = add_textbox(slide, MARGIN_X + 0.22, 1.03, CONTENT_W - 0.36, 0.46, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(ttf, action_takeaway, theme, font_pt=9.3, line_spacing=1.18, first=True)

    # Styled native editable PowerPoint table
    n_rows = len(rows) + 1
    n_cols = len(columns)
    table_y = 1.72
    table_h = min(4.32, 0.48 + len(rows) * 0.64)
    shape = slide.shapes.add_table(n_rows, n_cols, Inches(MARGIN_X), Inches(table_y), Inches(CONTENT_W), Inches(table_h))
    tbl = shape.table
    # Disable banding default styles to keep crisp custom colors
    tblPr = tbl._tbl.tblPr
    for attr in ("bandRow", "firstRow", "bandCol", "lastCol"):
        tblPr.set(attr, "0")

    scale = CONTENT_W / sum(col_widths)
    for j, cw in enumerate(col_widths):
        tbl.columns[j].width = Inches(cw * scale)

    def _set_cell_borders(cell, top=None, bottom=None, left=None, right=None, w_emu=9525):
        tcPr = cell._tc.get_or_add_tcPr()
        for side, col in (("lnL", left), ("lnR", right), ("lnT", top), ("lnB", bottom)):
            old = tcPr.find(qn(f"a:{side}"))
            if old is not None:
                tcPr.remove(old)
            ln = OxmlElement(f"a:{side}")
            if col is None:
                ln.set("w", "0")
                ln.append(OxmlElement("a:noFill"))
            else:
                ln.set("w", str(w_emu))
                sf = OxmlElement("a:solidFill")
                sc = OxmlElement("a:srgbClr")
                sc.set("val", col.lstrip("#"))
                sf.append(sc)
                ln.append(sf)
            tcPr.append(ln)

    # Header row
    tbl.rows[0].height = Inches(0.46)
    for j, col_name in enumerate(columns):
        cell = tbl.cell(0, j)
        cell.fill.solid()
        cell.fill.fore_color.rgb = rgb(theme["primary"])
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = Inches(0.08)
        cell.margin_right = Inches(0.08)
        cell.margin_top = Inches(0.04)
        cell.margin_bottom = Inches(0.04)
        _set_cell_borders(cell, bottom=theme["accent"], left=theme["primary"], right=theme["primary"], w_emu=19050)
        add_rich_paragraph(cell.text_frame, col_name, theme, font_pt=8.7, base_color="#FFFFFF", bold_base=True, align=PP_ALIGN.LEFT if j < n_cols - 1 else PP_ALIGN.CENTER, first=True)

    # Data rows
    data_row_h = (table_h - 0.46) / max(len(rows), 1)
    for i, rdata in enumerate(rows):
        tbl.rows[i + 1].height = Inches(data_row_h)
        is_last = highlight_last_row and (i == len(rows) - 1)
        bg_c = theme["accent_soft"] if is_last else ("#FFFFFF" if i % 2 == 0 else theme["surface"])
        b_col = theme["accent"] if is_last else theme["border"]
        for j, val in enumerate(rdata):
            cell = tbl.cell(i + 1, j)
            cell.fill.solid()
            cell.fill.fore_color.rgb = rgb(bg_c)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.08)
            cell.margin_right = Inches(0.08)
            cell.margin_top = Inches(0.05)
            cell.margin_bottom = Inches(0.05)
            _set_cell_borders(cell, top=b_col if is_last else None, bottom=b_col, w_emu=19050 if is_last else 9525)
            is_badge = val.strip() in ("✓", "◐", "✗")
            align = PP_ALIGN.CENTER if (is_badge or j == n_cols - 1 and len(val) <= 6) else PP_ALIGN.LEFT
            base_c = theme["primary"] if (j == 0 or is_last) else theme["text"]
            if val.strip() == "✓":
                base_c = theme["success"]
            elif val.strip() == "✗":
                base_c = theme["alert"]
            elif val.strip() == "◐":
                base_c = theme["accent"]
            add_rich_paragraph(
                cell.text_frame, val, theme,
                font_pt=12.0 if is_badge else 8.2,
                base_color=base_c,
                bold_base=(j == 0 or is_last or is_badge),
                align=align, line_spacing=1.15, first=True,
            )

    # Compact legend row below table
    ly = table_y + table_h + 0.16
    _, leg = add_textbox(slide, MARGIN_X, ly, CONTENT_W, 0.28, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(leg, "**Keterangan Status Cakupan:**   ++✓++ Terpenuhi penuh   ·   ^^◐^^ Parsial / terbatas   ·   !!✗!! Belum ditangani (*research gap utama*)", theme, font_pt=8.0, base_color=theme["muted"], first=True)
    return slide


def build_conceptual_framework(
    prs: Presentation,
    theme: dict[str, str],
    title: str,
    tabs: list[str],
    active_tab: str,
    page_label: str,
    lead_text: str,
    col_inputs: tuple[str, list[str]],
    col_process: tuple[str, list[str]],
    col_outputs: tuple[str, list[str]],
    hypotheses: list[tuple[str, str]],
    operational_note: str,
    logo_labels: tuple[str, str] = ("PRODI / LAB", "INSTITUSI"),
    logo_paths: tuple[str | None, str | None] = (None, None),
    section_kicker: str = "Bab 2 · Kerangka Konseptual",
):
    """Layout 6: Input (Variabel X) -> Proses/Mediasi -> Output (Variabel Y) + Hypothesis badges."""
    slide = _blank_slide(prs, theme)
    add_chrome(slide, title, tabs, active_tab, page_label, theme, logo_labels=logo_labels, logo_paths=logo_paths, section_kicker=section_kicker)

    _, ltf = add_textbox(slide, MARGIN_X, 0.98, CONTENT_W, 0.40, margin_lr=0)
    add_rich_paragraph(ltf, lead_text, theme, font_pt=9.3, first=True)

    cols = [
        (MARGIN_X, 3.60, col_inputs[0], col_inputs[1], theme["primary"], theme["primary_soft"]),
        (4.86, 3.60, col_process[0], col_process[1], theme["secondary"], theme["surface"]),
        (9.27, 3.61, col_outputs[0], col_outputs[1], theme["success"], theme["success_soft"]),
    ]
    hy, hh, body_y, body_h = 1.50, 0.42, 2.02, 2.86
    for idx, (cx, cw, htitle, items, hcol, bg_c) in enumerate(cols):
        hdr = add_rect(slide, cx, hy, cw, hh, fill_color=hcol, rounded=True, radius=0.14)
        set_shape_text(hdr, htitle, theme, font_pt=10.0, color="#FFFFFF", bold=True)
        add_rect(slide, cx, body_y, cw, body_h, fill_color=bg_c, line_color=hcol, line_pt=0.95, rounded=True, radius=0.05)
        n = max(len(items), 1)
        igap = 0.14
        ih = (body_h - 0.36 - igap * (n - 1)) / n
        for j, it in enumerate(items):
            iy = body_y + 0.18 + j * (ih + igap)
            card = add_rect(slide, cx + 0.18, iy, cw - 0.36, ih, fill_color="#FFFFFF", line_color=theme["border"], line_pt=0.8, rounded=True, radius=0.08)
            set_shape_text(card, it, theme, font_pt=8.7, color=theme["text"], align=PP_ALIGN.LEFT, margin_lr=0.14)
        if idx < 2:
            nx = cols[idx + 1][0]
            add_line(slide, cx + cw, body_y + body_h / 2, nx, body_y + body_h / 2, color=theme["primary"], pt=2.0, arrow_end=True)

    # Hypothesis badges strip
    hy_b = 5.08
    nh = max(len(hypotheses[:3]), 1)
    hgap = 0.22
    hw = (CONTENT_W - hgap * (nh - 1)) / nh
    for i, (hcode, htxt) in enumerate(hypotheses[:3]):
        hx = MARGIN_X + i * (hw + hgap)
        add_rect(slide, hx, hy_b, hw, 0.90, fill_color="#FFFFFF", line_color=theme["accent"], line_pt=1.0, rounded=True, radius=0.08)
        badge = add_rect(slide, hx + 0.14, hy_b + 0.14, 0.56, 0.28, fill_color=theme["accent"], rounded=True, radius=0.25)
        set_shape_text(badge, hcode, theme, font_pt=8.2, color="#FFFFFF", bold=True)
        _, htf = add_textbox(slide, hx + 0.80, hy_b + 0.10, hw - 0.92, 0.70, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
        add_rich_paragraph(htf, htxt, theme, font_pt=8.3, base_color=theme["text"], line_spacing=1.18, first=True)

    # Bottom operational definition strip
    add_rect(slide, MARGIN_X, 6.14, CONTENT_W, 0.48, fill_color=theme["surface"], line_color=theme["border"], line_pt=0.75, rounded=True, radius=0.06)
    _, otf = add_textbox(slide, MARGIN_X + 0.16, 6.18, CONTENT_W - 0.32, 0.40, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(otf, operational_note, theme, font_pt=8.1, base_color=theme["muted"], first=True)
    return slide


def build_methodology_pipeline(
    prs: Presentation,
    theme: dict[str, str],
    title: str,
    tabs: list[str],
    active_tab: str,
    page_label: str,
    lead_text: str,
    stages: list[dict],
    bottom_qa_note: str,
    logo_labels: tuple[str, str] = ("PRODI / LAB", "INSTITUSI"),
    logo_paths: tuple[str | None, str | None] = (None, None),
    section_kicker: str = "Bab 3 · Metodologi Penelitian",
):
    """Layout 7: Horizontal 4-5 stage numbered chevron pipeline with aligned detail cards."""
    slide = _blank_slide(prs, theme)
    add_chrome(slide, title, tabs, active_tab, page_label, theme, logo_labels=logo_labels, logo_paths=logo_paths, section_kicker=section_kicker)

    _, ltf = add_textbox(slide, MARGIN_X, 0.96, CONTENT_W, 0.42, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(ltf, lead_text, theme, font_pt=9.4, line_spacing=1.18, first=True)

    n = len(stages)
    gap = 0.14
    sw = (CONTENT_W - gap * (n - 1)) / max(n, 1)
    chev_y, chev_h = 1.50, 0.72
    card_y, card_h = 2.34, 3.60
    chev_colors = [theme["primary"], theme["secondary"], theme["primary"], theme["secondary"], theme["success"]]

    field_keys = [("Input / Data", "input"), ("Teknik & Alat", "method"), ("Parameter Uji", "params"), ("Luaran Tahap", "output")]
    for i, st in enumerate(stages):
        sx = MARGIN_X + i * (sw + gap)
        stype = MSO_SHAPE.PENTAGON if i == 0 else MSO_SHAPE.CHEVRON
        col = chev_colors[i % len(chev_colors)]
        ch = add_rect(slide, sx, chev_y, sw + (0.04 if i < n - 1 else 0), chev_h, fill_color=col, shape_type=stype)
        if len(ch.adjustments) > 0:
            ch.adjustments[0] = 0.13
        _, ctf = add_textbox(slide, sx + (0.14 if i == 0 else 0.24), chev_y + 0.06, sw - 0.34, chev_h - 0.12, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
        add_rich_paragraph(ctf, f"TAHAP {i + 1:02d}", theme, font_pt=6.8, base_color="#E2E8F0", bold_base=True, align=PP_ALIGN.CENTER, space_after_pt=1, first=True)
        add_rich_paragraph(ctf, st["title"], theme, font_pt=9.2, base_color="#FFFFFF", bold_base=True, align=PP_ALIGN.CENTER, line_spacing=1.1, first=False)

        # Icon + structured detail card below chevron
        add_rect(slide, sx, card_y, sw, card_h, fill_color="#FFFFFF", line_color=theme["border"], line_pt=0.85)
        add_rect(slide, sx, card_y, sw, 0.055, fill_color=col)
        ip = st.get("icon_path")
        text_top = card_y + 0.16
        if ip and Path(ip).exists():
            slide.shapes.add_picture(ip, Inches(sx + sw / 2 - 0.22), Inches(card_y + 0.14), width=Inches(0.44))
            text_top = card_y + 0.66

        block_h = (card_y + card_h - text_top - 0.12) / len(field_keys)
        for k_idx, (label, key) in enumerate(field_keys):
            fy = text_top + k_idx * block_h
            val = st.get(key, "-")
            if k_idx > 0:
                add_line(slide, sx + 0.12, fy - 0.03, sx + sw - 0.12, fy - 0.03, color="#E2E8F0", pt=0.65)
            _, ftf = add_textbox(slide, sx + 0.12, fy, sw - 0.24, block_h - 0.06, margin_lr=0)
            add_rich_paragraph(ftf, label.upper(), theme, font_pt=6.6, base_color=theme["accent"] if key == "output" else col, bold_base=True, space_after_pt=1.5, first=True)
            add_rich_paragraph(ftf, val, theme, font_pt=7.9, base_color=theme["text"], line_spacing=1.14, first=False)

    # Bottom QA / validity strip
    add_rect(slide, MARGIN_X, 6.10, CONTENT_W, 0.50, fill_color=theme["accent_soft"], line_color=theme["accent"], line_pt=0.9, rounded=True, radius=0.07)
    _, qtf = add_textbox(slide, MARGIN_X + 0.18, 6.14, CONTENT_W - 0.36, 0.42, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(qtf, bottom_qa_note, theme, font_pt=8.4, base_color=theme["text"], first=True)
    return slide


def build_chart_plus_insight(
    prs: Presentation,
    theme: dict[str, str],
    title: str,
    tabs: list[str],
    active_tab: str,
    page_label: str,
    lead_takeaway: str,
    chart_path: str,
    insights: list[str],
    source_note: str,
    insight_header: str = "Insight:",
    logo_labels: tuple[str, str] = ("PRODI / LAB", "INSTITUSI"),
    logo_paths: tuple[str | None, str | None] = (None, None),
    section_kicker: str = "Data Awal & Validasi",
):
    """Layout 8: Directly modeled on Slide 4.1 (NDVI Comparison) — Big Chart Left + 'Insight:' Sidebar Right."""
    slide = _blank_slide(prs, theme)
    add_chrome(slide, title, tabs, active_tab, page_label, theme, logo_labels=logo_labels, logo_paths=logo_paths, footer_source=source_note, section_kicker=section_kicker)

    # Analytical lead statement spanning top
    _, ltf = add_textbox(slide, MARGIN_X, 0.98, 7.95, 0.72, margin_lr=0.02)
    add_rich_paragraph(ltf, lead_takeaway, theme, font_pt=9.7, base_color=theme["text"], line_spacing=1.22, first=True)

    # Left 64% high-DPI chart frame
    cx, cy, cw, ch = MARGIN_X, 1.82, 8.05, 4.55
    add_rect(slide, cx, cy, cw, ch, fill_color="#FFFFFF", line_color=theme["border"], line_pt=0.75)
    _add_picture_fit(slide, chart_path, cx + 0.12, cy + 0.12, cw - 0.24, ch - 0.24)

    # Right 33% dedicated 'Insight:' sidebar panel
    ix, iy, iw, ih = cx + cw + 0.28, 1.00, SLIDE_W - MARGIN_X - (cx + cw + 0.28), 5.37
    add_rect(slide, ix, iy, iw, ih, fill_color=theme["surface"], line_color=theme["border"], line_pt=0.95)
    add_rect(slide, ix, iy, iw, 0.48, fill_color=theme["primary"])
    add_rect(slide, ix, iy + 0.48, iw, 0.045, fill_color=theme["accent"])
    _, ih_tf = add_textbox(slide, ix + 0.20, iy + 0.06, iw - 0.40, 0.36, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(ih_tf, insight_header, theme, font_pt=12.5, base_color="#FFFFFF", bold_base=True, first=True)

    # Structured square bullets inside Insight panel (vertically balanced inside each row)
    by = iy + 0.62
    avail_h = ih - 0.72
    n = max(len(insights), 1)
    step_h = avail_h / n
    for i, item in enumerate(insights):
        ry = by + i * step_h
        add_rect(slide, ix + 0.18, ry + step_h / 2 - 0.055, 0.11, 0.11, fill_color=theme["accent"] if i == n - 1 else theme["primary"])
        warn_if_overflow(item, iw - 0.50, step_h - 0.08, 8.8, f"insight_{i}")
        _, btf = add_textbox(slide, ix + 0.37, ry + 0.04, iw - 0.52, step_h - 0.08, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
        add_rich_paragraph(btf, item, theme, font_pt=8.8, base_color=theme["text"], line_spacing=1.22, first=True)
        if i < n - 1:
            add_line(slide, ix + 0.18, ry + step_h, ix + iw - 0.18, ry + step_h, color="#E2E8F0", pt=0.7)
    return slide


def build_dual_chart_comparison(
    prs: Presentation,
    theme: dict[str, str],
    title: str,
    tabs: list[str],
    active_tab: str,
    page_label: str,
    left_headline: str,
    left_chart_path: str,
    right_headline: str,
    right_chart_path: str,
    source_note: str,
    bottom_synthesis: str | None = None,
    logo_labels: tuple[str, str] = ("PRODI / LAB", "INSTITUSI"),
    logo_paths: tuple[str | None, str | None] = (None, None),
    section_kicker: str = "Data Awal & Evaluasi Komparatif",
):
    """Layout 9: Directly modeled on Slide 03 (PUP Evaluation) — Symmetrical Dual Analytical Charts."""
    slide = _blank_slide(prs, theme)
    add_chrome(slide, title, tabs, active_tab, page_label, theme, logo_labels=logo_labels, logo_paths=logo_paths, footer_source=source_note, section_kicker=section_kicker)

    col_w = (CONTENT_W - 0.36) / 2.0
    cols = [
        (MARGIN_X, left_headline, left_chart_path, theme["primary"]),
        (MARGIN_X + col_w + 0.36, right_headline, right_chart_path, theme["accent"]),
    ]
    for cx, head_txt, cpath, bar_c in cols:
        add_rect(slide, cx, 0.98, col_w, 0.80, fill_color=theme["surface"], line_color=theme["border"], line_pt=0.75)
        add_rect(slide, cx, 0.98, 0.07, 0.80, fill_color=bar_c)
        _, htf = add_textbox(slide, cx + 0.18, 1.04, col_w - 0.30, 0.68, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
        add_rich_paragraph(htf, head_txt, theme, font_pt=8.9, base_color=theme["text"], line_spacing=1.20, first=True)

        box_y, box_h = 1.90, 4.18 if bottom_synthesis else 4.52
        add_rect(slide, cx, box_y, col_w, box_h, fill_color="#FFFFFF", line_color=theme["border"], line_pt=0.75)
        _add_picture_fit(slide, cpath, cx + 0.10, box_y + 0.10, col_w - 0.20, box_h - 0.20)

    # Subtle center divider
    add_line(slide, MARGIN_X + col_w + 0.18, 1.02, MARGIN_X + col_w + 0.18, 6.08 if bottom_synthesis else 6.42, color=theme["border"], pt=0.8)

    if bottom_synthesis:
        add_rect(slide, MARGIN_X, 6.18, CONTENT_W, 0.42, fill_color=theme["primary_soft"], line_color=theme["primary"], line_pt=0.75, rounded=True, radius=0.08)
        _, stf = add_textbox(slide, MARGIN_X + 0.18, 6.21, CONTENT_W - 0.36, 0.36, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
        add_rich_paragraph(stf, bottom_synthesis, theme, font_pt=8.3, base_color=theme["text"], first=True)
    return slide


def build_timeline_luaran(
    prs: Presentation,
    theme: dict[str, str],
    title: str,
    tabs: list[str],
    active_tab: str,
    page_label: str,
    months: list[str],
    tasks: list[tuple[str, int, int, str]],
    luaran_cards: list[dict],
    readiness_banner: str,
    logo_labels: tuple[str, str] = ("PRODI / LAB", "INSTITUSI"),
    logo_paths: tuple[str | None, str | None] = (None, None),
    section_kicker: str = "Bab 3 · Jadwal & Target Luaran",
):
    """Layout 10: Native editable Consulting Gantt Matrix (left 62%) + Target Luaran cards (right 35%)."""
    slide = _blank_slide(prs, theme)
    add_chrome(slide, title, tabs, active_tab, page_label, theme, logo_labels=logo_labels, logo_paths=logo_paths, section_kicker=section_kicker)

    # Left: Gantt matrix
    gx, gw = MARGIN_X, 7.82
    gy, gh = 1.04, 4.78
    add_rect(slide, gx, gy, gw, gh, fill_color="#FFFFFF", line_color=theme["border"], line_pt=0.85, rounded=True, radius=0.03)
    hdr_h = 0.46
    lbl_w = 2.74
    nm = len(months)
    mw = (gw - lbl_w) / max(nm, 1)

    add_rect(slide, gx, gy, lbl_w, hdr_h, fill_color=theme["primary"])
    _, hl = add_textbox(slide, gx + 0.14, gy, lbl_w - 0.20, hdr_h, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(hl, "Tahap / Kegiatan Riset", theme, font_pt=8.7, base_color="#FFFFFF", bold_base=True, first=True)

    for m_idx, m_lbl in enumerate(months):
        mx = gx + lbl_w + m_idx * mw
        add_rect(slide, mx, gy, mw, hdr_h, fill_color=theme["primary"], line_color="#2D4A7A", line_pt=0.6)
        _, mtf = add_textbox(slide, mx, gy, mw, hdr_h, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
        add_rich_paragraph(mtf, m_lbl, theme, font_pt=8.3, base_color="#FFFFFF", bold_base=True, align=PP_ALIGN.CENTER, first=True)

    nt = max(len(tasks), 1)
    rh = (gh - hdr_h) / nt
    for t_idx, (t_name, start_m, end_m, phase_tag) in enumerate(tasks):
        ry = gy + hdr_h + t_idx * rh
        bg = "#FFFFFF" if t_idx % 2 == 0 else theme["surface"]
        add_rect(slide, gx, ry, gw, rh, fill_color=bg, line_color="#E2E8F0", line_pt=0.5)
        # Vertical month grid lines
        for m_idx in range(nm):
            mx = gx + lbl_w + m_idx * mw
            add_line(slide, mx, ry, mx, ry + rh, color="#E2E8F0", pt=0.6)
        _, ttf = add_textbox(slide, gx + 0.14, ry, lbl_w - 0.22, rh, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
        add_rich_paragraph(ttf, t_name, theme, font_pt=8.2, base_color=theme["text"], bold_base=(phase_tag == "milestone"), first=True)

        # Gantt bar (1-indexed months inclusive)
        bx = gx + lbl_w + (start_m - 1) * mw + 0.06
        bw = (end_m - start_m + 1) * mw - 0.12
        bh = rh * 0.50
        by = ry + (rh - bh) / 2
        if phase_tag == "prep":
            bcol = theme["primary"]
        elif phase_tag == "field":
            bcol = theme["secondary"]
        elif phase_tag == "analysis":
            bcol = theme["success"]
        else:
            bcol = theme.get("milestone", theme["accent"])
        bar = add_rect(slide, bx, by, max(bw, 0.22), bh, fill_color=bcol, rounded=True, radius=0.25)
        bar_label = f"B{start_m}–B{end_m}" if end_m > start_m else (f"★ B{start_m}" if phase_tag == "milestone" else f"B{start_m}")
        set_shape_text(bar, bar_label, theme, font_pt=6.8, color="#FFFFFF", bold=True, margin_lr=0.02)

    # Legend under Gantt
    add_rect(slide, gx, gy + gh + 0.10, gw, 0.30, fill_color=theme["surface"], line_color=theme["border"], line_pt=0.6, rounded=True, radius=0.15)
    leg_items = [("Persiapan", theme["primary"]), ("Eksekusi / Data", theme["secondary"]), ("Analisis & Validasi", theme["success"]), ("Milestone / Sidang", theme.get("milestone", theme["accent"]))]
    lx_cur = gx + 0.18
    for ltxt, lcol in leg_items:
        add_rect(slide, lx_cur, gy + gh + 0.19, 0.20, 0.12, fill_color=lcol, rounded=True, radius=0.25)
        _, ltb = add_textbox(slide, lx_cur + 0.26, gy + gh + 0.12, 1.50, 0.26, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
        add_rich_paragraph(ltb, ltxt, theme, font_pt=7.5, base_color=theme["muted"], bold_base=True, first=True)
        lx_cur += 1.88

    # Right: Target Luaran & Kontribusi stacked cards
    rx = gx + gw + 0.28
    rw = SLIDE_W - MARGIN_X - rx
    hdr_r = add_rect(slide, rx, gy, rw, hdr_h, fill_color=theme["accent"], rounded=True, radius=0.12)
    set_shape_text(hdr_r, "Target Luaran & Kontribusi", theme, font_pt=10.2, color="#FFFFFF", bold=True)

    nc = max(len(luaran_cards[:4]), 1)
    cgap = 0.14
    cy_start = gy + hdr_h + 0.14
    ch = (gh - hdr_h - 0.14 - cgap * (nc - 1)) / nc
    for i, card in enumerate(luaran_cards[:4]):
        cy = cy_start + i * (ch + cgap)
        add_rect(slide, rx, cy, rw, ch, fill_color=theme["surface"], line_color=theme["border"], line_pt=0.85)
        add_rect(slide, rx, cy, 0.065, ch, fill_color=theme["primary"] if i % 2 == 0 else theme["success"])
        ip = card.get("icon_path")
        tx = rx + 0.18
        if ip and Path(ip).exists():
            slide.shapes.add_picture(ip, Inches(rx + 0.15), Inches(cy + ch / 2 - 0.22), width=Inches(0.44))
            tx = rx + 0.70
        _, ctf = add_textbox(slide, tx, cy + 0.08, rx + rw - tx - 0.12, ch - 0.16, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
        add_rich_paragraph(ctf, card["title"], theme, font_pt=9.3, base_color=theme["primary"], bold_base=True, space_after_pt=2, first=True)
        add_rich_paragraph(ctf, card["desc"], theme, font_pt=8.0, base_color=theme["text"], line_spacing=1.15, first=False)

    # Bottom readiness strip
    add_rect(slide, MARGIN_X, 6.26, CONTENT_W, 0.44, fill_color=theme["primary"], rounded=True, radius=0.08)
    _, rtf = add_textbox(slide, MARGIN_X + 0.20, 6.29, CONTENT_W - 0.40, 0.38, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(rtf, readiness_banner, theme, font_pt=8.6, base_color="#FFFFFF", align=PP_ALIGN.CENTER, first=True)
    return slide


# ===========================================================================
# v2.0 McKINSEY EDITORIAL & EXECUTIVE MULTI-MODULE EXHIBIT SYSTEM
# Dense, hairline-driven, Georgia Serif + Segoe UI, dark/light/split rhythm.
# ===========================================================================

def _mc_bg(prs: Presentation, color: str):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = rgb(color)
    return slide


def _set_cell_borders_mc(cell, top=None, bottom=None, left=None, right=None, w_emu=9525):
    tcPr = cell._tc.get_or_add_tcPr()
    for side, col in (("lnL", left), ("lnR", right), ("lnT", top), ("lnB", bottom)):
        old = tcPr.find(qn(f"a:{side}"))
        if old is not None:
            tcPr.remove(old)
        ln = OxmlElement(f"a:{side}")
        if col is None:
            ln.set("w", "0")
            ln.append(OxmlElement("a:noFill"))
        else:
            ln.set("w", str(w_emu))
            sf = OxmlElement("a:solidFill")
            sc = OxmlElement("a:srgbClr")
            sc.set("val", col.lstrip("#"))
            sf.append(sc)
            ln.append(sf)
        tcPr.append(ln)


def add_circle_arrow(slide, cx: float, cy: float, diameter: float = 0.25, bg: str = "#0F172A", fg: str = "#FFFFFF", symbol: str = "›"):
    """Signature McKinsey/UI circular directional connector badge."""
    ov = add_rect(slide, cx - diameter / 2, cy - diameter / 2, diameter, diameter, fill_color=bg, line_color="#FFFFFF", line_pt=1.0, shape_type=MSO_SHAPE.OVAL)
    tf = ov.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(0)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = symbol
    r.font.name = FONT_NAME
    r.font.size = Pt(12.5)
    r.font.bold = True
    r.font.color.rgb = rgb(fg)
    return ov


def add_mckinsey_chrome(
    slide,
    title: str,
    subtitle: str | None,
    steps: list[str],
    active_step: str,
    footer_left: str,
    footer_right: str,
    theme: dict[str, str],
    dark: bool = False,
):
    """Ultra-slim McKinsey top progress stepper + Georgia serif headline + hairline footer."""
    mx = 0.38
    cw = SLIDE_W - 2 * mx
    bg_step = theme.get("dark_card", "#132E57") if dark else "#FFFFFF"
    bd_step = theme.get("dark_border", "#284B82") if dark else "#CBD5E1"
    fg_inactive = "#94A3B8" if dark else "#475569"
    active_fill = theme.get("sky", "#38BDF8") if dark else theme["primary"]
    active_fg = theme["primary"] if dark else "#FFFFFF"

    # Top sleek stepper row (y=0.13", h=0.22")
    n = max(len(steps), 1)
    gap = 0.08
    sw = (cw - gap * (n - 1)) / n
    for i, st in enumerate(steps):
        sx = mx + i * (sw + gap)
        is_act = st.strip().lower() == active_step.strip().lower()
        pill = add_rect(
            slide, sx, 0.13, sw, 0.22,
            fill_color=active_fill if is_act else bg_step,
            line_color=active_fill if is_act else bd_step,
            line_pt=0.75, rounded=True, radius=0.45,
        )
        set_shape_text(pill, st.upper(), theme, font_pt=5.6, color=active_fg if is_act else fg_inactive, bold=True, margin_lr=0.02, margin_tb=0.0)
        for _r in pill.text_frame.paragraphs[0].runs:
            _set_run_spacing(_r, 50)

    # Editorial Display Action Title (Poppins by default, or preset serif/sans)
    t_col = "#FFFFFF" if dark else theme["primary"]
    t_pt = 15.6 if len(title) > 68 else 17.2
    _, ttf = add_textbox(slide, mx, 0.40, cw, 0.40, margin_lr=0, margin_tb=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(ttf, title, theme, font_pt=t_pt, base_color=t_col, bold_base=True, font_name=theme.get("font_display", SERIF_FONT), line_spacing=1.08, first=True, letter_spacing=-25)

    # Optional 1-2 line tight analytical subtitle
    rule_y = 0.84
    if subtitle:
        s_col = "#CBD5E1" if dark else "#334155"
        _, stf = add_textbox(slide, mx, 0.79, cw, 0.33, margin_lr=0, margin_tb=0, anchor=MSO_ANCHOR.TOP)
        add_rich_paragraph(stf, subtitle, theme, font_pt=8.1, base_color=s_col, line_spacing=1.16, first=True)
        rule_y = 1.15

    # Razor hairline header divider
    add_line(slide, mx, rule_y, SLIDE_W - mx, rule_y, color=theme.get("dark_border", "#284B82") if dark else "#CBD5E1", pt=0.75)

    # Razor-thin footer (y=7.19"..7.42")
    f_line = theme.get("dark_border", "#284B82") if dark else "#CBD5E1"
    f_col = "#94A3B8" if dark else "#64748B"
    add_line(slide, mx, 7.18, SLIDE_W - mx, 7.18, color=f_line, pt=0.65)
    _, fl = add_textbox(slide, mx, 7.21, 9.2, 0.22, margin_lr=0, margin_tb=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(fl, footer_left, theme, font_pt=6.4, base_color=f_col, first=True)
    _, fr = add_textbox(slide, SLIDE_W - mx - 3.2, 7.21, 3.2, 0.22, margin_lr=0, margin_tb=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(fr, footer_right, theme, font_pt=6.5, base_color=f_col, bold_base=True, align=PP_ALIGN.RIGHT, first=True)


def build_mckinsey_cover(
    prs: Presentation,
    theme: dict[str, str],
    kicker: str,
    title: str,
    abstract: str,
    metadata: list[tuple[str, str]],
    institution: str,
    chapters: list[str],
    footnote: str = "Contoh Penerapan Skill v2 — Data & Angka Bersifat Ilustratif",
):
    """v2 Layout 1: Full Deep-Navy Editorial McKinsey Cover (Georgia Serif + Geometric Accent)."""
    dark_bg = theme.get("dark_bg", "#0B1E3B")
    royal = theme.get("royal", "#1D4ED8")
    sky = theme.get("sky", "#38BDF8")
    dark_card = theme.get("dark_card", "#132E57")
    dark_bd = theme.get("dark_border", "#284B82")

    slide = _mc_bg(prs, dark_bg)

    # Geometric McKinsey right-edge architectural bars
    add_rect(slide, 11.45, 0, 1.883, SLIDE_H, fill_color="#0E274E")
    add_rect(slide, 11.98, 0, 1.353, SLIDE_H, fill_color=royal)
    add_rect(slide, 12.68, 0, 0.653, SLIDE_H, fill_color=sky)
    add_rect(slide, 0, 0, 11.45, 0.08, fill_color=sky)

    # Subtle top bar inside dark canvas
    _, itf = add_textbox(slide, 0.66, 0.56, 8.2, 0.34, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(itf, institution.upper(), theme, font_pt=8.0, base_color="#CBD5E1", bold_base=True, first=True, letter_spacing=65)

    # Kicker pill
    kp = add_rect(slide, 0.66, 1.18, 3.85, 0.30, fill_color=dark_card, line_color=sky, line_pt=0.9, rounded=True, radius=0.45)
    set_shape_text(kp, kicker.upper(), theme, font_pt=6.8, color=sky, bold=True)
    for _r in kp.text_frame.paragraphs[0].runs:
        _set_run_spacing(_r, 55)

    # Monumental Display Title
    t_pt = 24.0 if len(title) > 95 else 26.8
    _, ttf = add_textbox(slide, 0.66, 1.72, 10.15, 2.25, margin_lr=0, anchor=MSO_ANCHOR.TOP)
    add_rich_paragraph(ttf, title, theme, font_pt=t_pt, base_color="#FFFFFF", bold_base=True, font_name=theme.get("font_display", SERIF_FONT), line_spacing=1.20, first=True, letter_spacing=-30)

    # Accent hairline + Executive abstract strip
    add_rect(slide, 0.66, 3.98, 1.40, 0.055, fill_color=sky)
    add_rect(slide, 0.66, 4.20, 10.15, 0.88, fill_color=dark_card, line_color=dark_bd, line_pt=0.85)
    add_rect(slide, 0.66, 4.20, 0.06, 0.88, fill_color=sky)
    _, atf = add_textbox(slide, 0.88, 4.30, 9.75, 0.68, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(atf, abstract, theme, font_pt=9.8, base_color="#E2E8F0", line_spacing=1.24, first=True)

    # 4-column Metadata Strip
    my, mw = 5.34, 10.15
    col_w = mw / 4.0
    add_line(slide, 0.66, my, 0.66 + mw, my, color=dark_bd, pt=0.85)
    for i, (k, v) in enumerate(metadata[:4]):
        cx = 0.66 + i * col_w
        if i > 0:
            add_line(slide, cx - 0.08, my + 0.14, cx - 0.08, my + 0.72, color=dark_bd, pt=0.7)
        _, mtf = add_textbox(slide, cx, my + 0.12, col_w - 0.18, 0.64, margin_lr=0)
        add_rich_paragraph(mtf, k.upper(), theme, font_pt=6.8, base_color=sky, bold_base=True, space_after_pt=3, first=True)
        add_rich_paragraph(mtf, v, theme, font_pt=8.7, base_color="#FFFFFF", bold_base=True, line_spacing=1.18, first=False)

    # Bottom Chapter Navigation Strip
    cy_bar = 6.32
    add_line(slide, 0.66, cy_bar - 0.08, 0.66 + mw, cy_bar - 0.08, color=dark_bd, pt=0.7)
    n = max(len(chapters), 1)
    cw_ch = mw / n
    for i, ch in enumerate(chapters):
        cx = 0.66 + i * cw_ch
        _, ctf = add_textbox(slide, cx, cy_bar, cw_ch - 0.14, 0.50, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
        add_rich_paragraph(ctf, f"0{i + 1}", theme, font_pt=7.2, base_color=sky, bold_base=True, font_name=theme.get("font_display", SERIF_FONT), space_after_pt=1, first=True)
        add_rich_paragraph(ctf, ch, theme, font_pt=7.5, base_color="#CBD5E1", line_spacing=1.1, first=False)

    # Bottom footnote
    _, ftf = add_textbox(slide, 0.66, 6.96, 10.15, 0.30, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(ftf, f"*{footnote}*", theme, font_pt=7.0, base_color="#94A3B8", first=True)
    return slide


def build_mckinsey_mechanism_table(
    prs: Presentation,
    theme: dict[str, str],
    title: str,
    subtitle: str,
    steps: list[str],
    active_step: str,
    col_headers: tuple[str, str, str],
    rows: list[dict],
    footer_left: str,
    footer_right: str,
    bottom_note: str | None = None,
):
    """v2 Layout 2: Borderless 3-column McKinsey Mechanism Table (modeled on @afirido Slide 1)."""
    slide = _mc_bg(prs, theme["canvas"])
    add_mckinsey_chrome(slide, title, subtitle, steps, active_step, footer_left, footer_right, theme, dark=False)

    mx = 0.38
    cw = SLIDE_W - 2 * mx
    c1_x, c1_w = mx, 2.75
    c2_x, c2_w = mx + 2.95, 5.20
    c3_x, c3_w = mx + 8.38, cw - 8.38

    # Clean column headers with thick navy bottom rule
    hy = 1.28
    for hx, hw, htxt in ((c1_x, c1_w, col_headers[0]), (c2_x, c2_w, col_headers[1]), (c3_x, c3_w, col_headers[2])):
        _, htf = add_textbox(slide, hx, hy, hw, 0.28, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
        add_rich_paragraph(htf, htxt, theme, font_pt=9.6, base_color=theme["primary"], bold_base=True, font_name=theme.get("font_display", SERIF_FONT), first=True)
    add_line(slide, mx, hy + 0.32, mx + cw, hy + 0.32, color=theme["primary"], pt=1.25)

    # Subtle vertical dashed column guide between col 1 & 2
    row_top = hy + 0.38
    avail_h = 5.02 if bottom_note else 5.36
    n = max(len(rows), 1)
    rh = avail_h / n
    add_line(slide, c2_x - 0.10, row_top, c2_x - 0.10, row_top + avail_h, color="#CBD5E1", pt=0.8, dash="dash")
    add_line(slide, c3_x - 0.11, row_top, c3_x - 0.11, row_top + avail_h, color="#E2E8F0", pt=0.75)

    for i, r in enumerate(rows):
        ry = row_top + i * rh
        cy_mid = ry + rh / 2
        if i > 0:
            add_line(slide, mx, ry, mx + cw, ry, color="#CBD5E1", pt=0.65)

        # Col 1: circular medallion icon + bold title
        mp = r.get("medallion_path")
        if mp and Path(mp).exists():
            slide.shapes.add_picture(mp, Inches(c1_x + 0.04), Inches(cy_mid - 0.34), width=Inches(0.68))
        _, mtf = add_textbox(slide, c1_x + 0.82, ry + 0.10, c1_w - 0.96, rh - 0.20, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
        add_rich_paragraph(mtf, r["mechanism"], theme, font_pt=9.6, base_color=theme["primary"], bold_base=True, line_spacing=1.18, first=True)
        if r.get("tag"):
            add_rich_paragraph(mtf, r["tag"], theme, font_pt=6.8, base_color=theme.get("royal", "#1D4ED8"), bold_base=True, space_before_pt=2, first=False)

        # Signature black circular '>' connector on divider line
        add_circle_arrow(slide, c2_x - 0.10, cy_mid, diameter=0.24, bg="#0F172A", fg="#FFFFFF")

        # Col 2: tight analytical explanation
        _, etf = add_textbox(slide, c2_x + 0.06, ry + 0.08, c2_w - 0.16, rh - 0.16, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
        add_rich_paragraph(etf, r["explanation"], theme, font_pt=8.4, base_color=theme["text"], line_spacing=1.22, first=True)

        # Col 3: Monumental Georgia KPI + 2-3 line contextual note
        kpi_col = theme["alert"] if r.get("alert") else theme["primary"]
        _, ktf = add_textbox(slide, c3_x + 0.02, ry + 0.08, 1.48, rh - 0.16, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
        k_pt = 19.0 if len(r["kpi"]) > 5 else 22.5
        add_rich_paragraph(ktf, r["kpi"], theme, font_pt=k_pt, base_color=kpi_col, bold_base=True, font_name=theme.get("font_kpi", SERIF_FONT), align=PP_ALIGN.CENTER, first=True, letter_spacing=-20)

        _, ctf = add_textbox(slide, c3_x + 1.54, ry + 0.08, c3_w - 1.58, rh - 0.16, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
        add_rich_paragraph(ctf, r["kpi_note"], theme, font_pt=7.7, base_color="#334155", line_spacing=1.18, first=True)

    if bottom_note:
        add_rect(slide, mx, 6.72, cw, 0.36, fill_color=theme["primary_soft"], line_color=theme["primary"], line_pt=0.75)
        add_rect(slide, mx, 6.72, 0.06, 0.36, fill_color=theme.get("royal", "#1D4ED8"))
        _, btf = add_textbox(slide, mx + 0.18, 6.74, cw - 0.28, 0.32, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
        add_rich_paragraph(btf, bottom_note, theme, font_pt=7.8, base_color=theme["text"], first=True)
    return slide


def build_mckinsey_urgency_funnel(
    prs: Presentation,
    theme: dict[str, str],
    title: str,
    subtitle: str,
    steps: list[str],
    active_step: str,
    section_subhead: str,
    left_headers: tuple[str, str],
    trend_rows: list[tuple[str, str, str]],
    funnel_title: str,
    funnel_tiers: list[dict],
    takeaway_box: str,
    footer_left: str,
    footer_right: str,
):
    """v2 Layout 3: Capsule Trend Rows -> '>' -> 3-Tier Inverted Funnel (modeled on @afirido Slide 2)."""
    slide = _mc_bg(prs, theme["canvas"])
    add_mckinsey_chrome(slide, title, subtitle, steps, active_step, footer_left, footer_right, theme, dark=False)

    mx = 0.38
    cw = SLIDE_W - 2 * mx

    # Section subhead
    _, sh_tf = add_textbox(slide, mx, 1.25, cw, 0.30, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(sh_tf, section_subhead, theme, font_pt=10.6, base_color=theme["primary"], bold_base=True, font_name=theme.get("font_display", SERIF_FONT), first=True)

    # LEFT: 4 descending color-graded capsules dashed-linked to white stat pills
    lx, lw = mx, 5.20
    _, lh1 = add_textbox(slide, lx, 1.66, 1.80, 0.24, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(lh1, left_headers[0], theme, font_pt=8.4, base_color=theme["primary"], bold_base=True, align=PP_ALIGN.CENTER, first=True)
    _, lh2 = add_textbox(slide, lx + 2.48, 1.66, 2.70, 0.24, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(lh2, left_headers[1], theme, font_pt=8.4, base_color=theme["primary"], bold_base=True, align=PP_ALIGN.CENTER, first=True)

    cap_colors = ["#0B1E3B", "#1D4ED8", "#2563EB", "#38BDF8"]
    row_y0 = 2.02
    row_step = 1.02
    for i, (yr, val, note) in enumerate(trend_rows[:4]):
        ry = row_y0 + i * row_step
        cap = add_rect(slide, lx + 0.04, ry, 1.72, 0.62, fill_color=cap_colors[i % 4], rounded=True, radius=0.50)
        set_shape_text(cap, yr, theme, font_pt=11.5, color="#FFFFFF", bold=True)
        # Dashed connector
        add_line(slide, lx + 1.78, ry + 0.31, lx + 2.48, ry + 0.31, color="#64748B", pt=1.1, dash="dash")
        # Elevated crisp white stat pill
        pill = add_rect(slide, lx + 2.48, ry - 0.04, 2.68, 0.70, fill_color="#FFFFFF", line_color="#CBD5E1", line_pt=0.95, rounded=True, radius=0.45)
        _, ptf = add_textbox(slide, lx + 2.64, ry - 0.01, 2.36, 0.64, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
        add_rich_paragraph(ptf, val, theme, font_pt=13.5, base_color=theme["primary"], bold_base=True, font_name=theme.get("font_display", SERIF_FONT), align=PP_ALIGN.CENTER, space_after_pt=1, first=True)
        add_rich_paragraph(ptf, note, theme, font_pt=6.8, base_color="#64748B", align=PP_ALIGN.CENTER, first=False)

    # Center dashed divider + signature black '>' badge
    cx_div = 5.88
    add_line(slide, cx_div, 1.72, cx_div, 5.95, color="#CBD5E1", pt=0.85, dash="dash")
    add_circle_arrow(slide, cx_div, 3.82, diameter=0.34, bg="#0F172A", fg="#FFFFFF")

    # RIGHT: 3-tier Inverted Pyramid/Funnel (NEVER put text inside rotated shape!)
    rx = 6.24
    _, fhdr = add_textbox(slide, rx, 1.66, 3.20, 0.24, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(fhdr, f"*{funnel_title}*", theme, font_pt=8.4, base_color=theme["muted"], font_name=theme.get("font_display", SERIF_FONT), first=True)

    f_cx = rx + 1.38
    f_colors = ["#0B1E3B", "#1D4ED8", "#38BDF8"]
    top_widths = [2.68, 1.88, 1.08]
    bot_widths = [1.88, 1.08, 0.0]
    tier_h = 1.24
    tier_gap = 0.08
    fy0 = 2.02
    desc_x = rx + 2.94
    desc_w = SLIDE_W - mx - desc_x

    for i, tier in enumerate(funnel_tiers[:3]):
        ty = fy0 + i * (tier_h + tier_gap)
        wt = top_widths[i]
        wb = bot_widths[i]
        if i < 2:
            sh = add_rect(slide, f_cx - wt / 2, ty, wt, tier_h, fill_color=f_colors[i], shape_type=MSO_SHAPE.TRAPEZOID)
            if len(sh.adjustments) > 0:
                sh.adjustments[0] = max(0.05, min(0.45, (wt - wb) / (2.0 * wt)))
            sh.rotation = 180
        else:
            sh = add_rect(slide, f_cx - wt / 2, ty, wt, tier_h, fill_color=f_colors[i], shape_type=MSO_SHAPE.ISOSCELES_TRIANGLE)
            sh.rotation = 180

        # Unrotated white circular icon medallion overlaid cleanly on top of inverted tier
        mp = tier.get("medallion_path")
        ic_y = ty + (0.28 if i < 2 else 0.14)
        if mp and Path(mp).exists():
            slide.shapes.add_picture(mp, Inches(f_cx - 0.31), Inches(ic_y), width=Inches(0.62))

        # Horizontal hairline pointer + explanatory text block beside funnel
        conn_start = f_cx + (wt + wb) / 4.0 + 0.05
        add_line(slide, conn_start, ty + tier_h / 2, desc_x - 0.06, ty + tier_h / 2, color=f_colors[i], pt=1.1, arrow_end=True)
        _, dtf = add_textbox(slide, desc_x, ty + 0.06, desc_w, tier_h - 0.12, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
        add_rich_paragraph(dtf, tier["title"], theme, font_pt=8.4, base_color=f_colors[i] if i < 2 else "#0284C7", bold_base=True, font_name=theme.get("font_display", SERIF_FONT), space_after_pt=2, first=True)
        add_rich_paragraph(dtf, tier["desc"], theme, font_pt=8.0, base_color=theme["text"], line_spacing=1.20, first=False)

    # Bottom full-width bordered synthesis box
    add_rect(slide, mx, 6.22, cw, 0.78, fill_color="#F8FAFC", line_color=theme["primary"], line_pt=0.95)
    add_rect(slide, mx, 6.22, 0.08, 0.78, fill_color=theme.get("royal", "#1D4ED8"))
    _, tkf = add_textbox(slide, mx + 0.24, 6.28, cw - 0.42, 0.66, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(tkf, takeaway_box, theme, font_pt=8.8, base_color=theme["text"], line_spacing=1.22, first=True)
    return slide


def build_mckinsey_dark_concentric(
    prs: Presentation,
    theme: dict[str, str],
    title: str,
    subtitle: str,
    steps: list[str],
    active_step: str,
    outer_label: str,
    inner_label: str,
    quad_items: list[dict],
    detail_cards: list[dict],
    footer_left: str,
    footer_right: str,
):
    """v2 Layout 4: Full Deep-Navy slide with Concentric Onion Diagram + 4 Dark Stacked Cards (@afirido Slide 3)."""
    dark_bg = theme.get("dark_bg", "#0B1E3B")
    dark_card = theme.get("dark_card", "#132E57")
    dark_bd = theme.get("dark_border", "#284B82")
    royal = theme.get("royal", "#1D4ED8")
    sky = theme.get("sky", "#38BDF8")

    slide = _mc_bg(prs, dark_bg)
    add_mckinsey_chrome(slide, title, subtitle, steps, active_step, footer_left, footer_right, theme, dark=True)

    # LEFT: Concentric circle onion diagram (outer royal -> inner sky -> 2x2 white medallions)
    cx, cy = 2.96, 4.18
    r_out, r_mid = 2.38, 1.88
    add_rect(slide, cx - r_out, cy - r_out, 2 * r_out, 2 * r_out, fill_color=royal, line_color="#60A5FA", line_pt=1.3, shape_type=MSO_SHAPE.OVAL)
    _, olbl = add_textbox(slide, cx - 1.2, cy - r_out + 0.14, 2.4, 0.34, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(olbl, outer_label, theme, font_pt=11.0, base_color="#FFFFFF", bold_base=True, font_name=theme.get("font_display", SERIF_FONT), align=PP_ALIGN.CENTER, first=True)

    add_rect(slide, cx - r_mid, cy - r_mid + 0.22, 2 * r_mid, 2 * r_mid, fill_color=sky, line_color="#E0F2FE", line_pt=1.2, shape_type=MSO_SHAPE.OVAL)
    _, ilbl = add_textbox(slide, cx - 1.0, cy - r_mid + 0.32, 2.0, 0.32, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(ilbl, inner_label, theme, font_pt=9.6, base_color=dark_bg, bold_base=True, font_name=theme.get("font_display", SERIF_FONT), align=PP_ALIGN.CENTER, first=True)

    # 2x2 grid of crisp white circular medallions inside inner ring
    offsets = [(-0.74, -0.34), (0.74, -0.34), (-0.74, 0.90), (0.74, 0.90)]
    q_d = 1.20
    for i, item in enumerate(quad_items[:4]):
        qx = cx + offsets[i][0]
        qy = cy + offsets[i][1]
        add_rect(slide, qx - q_d / 2, qy - q_d / 2, q_d, q_d, fill_color="#FFFFFF", line_color=dark_bg, line_pt=1.0, shape_type=MSO_SHAPE.OVAL)
        mp = item.get("icon_path")
        if mp and Path(mp).exists():
            slide.shapes.add_picture(mp, Inches(qx - 0.23), Inches(qy - 0.44), width=Inches(0.46))
        _, qtf = add_textbox(slide, qx - 0.50, qy + 0.04, 1.00, 0.48, margin_lr=0, anchor=MSO_ANCHOR.TOP)
        add_rich_paragraph(qtf, item["label"], theme, font_pt=6.7, base_color=dark_bg, bold_base=True, align=PP_ALIGN.CENTER, line_spacing=1.08, first=True)

    # RIGHT: 4 dense stacked dark-blue bordered cards
    rx = 5.72
    rw = SLIDE_W - 0.38 - rx
    top_y, avail_h = 1.40, 5.54
    gap = 0.16
    ch = (avail_h - gap * 3) / 4.0
    for i, card in enumerate(detail_cards[:4]):
        ry = top_y + i * (ch + gap)
        add_rect(slide, rx, ry, rw, ch, fill_color=dark_card, line_color=dark_bd, line_pt=0.95, rounded=True, radius=0.06)
        add_rect(slide, rx, ry, 0.065, ch, fill_color=sky if i % 2 == 1 else royal)

        # White circular icon medallion inside card
        mp = card.get("medallion_path")
        if mp and Path(mp).exists():
            slide.shapes.add_picture(mp, Inches(rx + 0.20), Inches(ry + ch / 2 - 0.34), width=Inches(0.68))

        # Number badge + Headline + 3-line description
        num = add_rect(slide, rx + 1.04, ry + 0.16, 0.30, 0.26, fill_color=royal, rounded=True, radius=0.30)
        set_shape_text(num, str(i + 1), theme, font_pt=8.2, color="#FFFFFF", bold=True, margin_lr=0, margin_tb=0)
        _, htf = add_textbox(slide, rx + 1.42, ry + 0.12, rw - 1.62, 0.34, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
        add_rich_paragraph(htf, card["title"], theme, font_pt=9.4, base_color="#FFFFFF", bold_base=True, font_name=theme.get("font_display", SERIF_FONT), first=True)

        _, dtf = add_textbox(slide, rx + 1.04, ry + 0.46, rw - 1.24, ch - 0.56, margin_lr=0, anchor=MSO_ANCHOR.TOP)
        add_rich_paragraph(dtf, card["desc"], theme, font_pt=7.8, base_color="#CBD5E1", line_spacing=1.20, first=True)
    return slide


def build_mckinsey_findings_matrix(
    prs: Presentation,
    theme: dict[str, str],
    title: str,
    subtitle: str,
    steps: list[str],
    active_step: str,
    findings: list[dict],
    matrix_chart_path: str,
    legend_items: list[tuple[str, str, str]],
    footer_left: str,
    footer_right: str,
):
    """v2 Layout 5: Temuan 1-4 List + Dashed '>' + 4x4 Quadrant Heatmap Matrix + Legend (@afirido Slide 4)."""
    slide = _mc_bg(prs, theme["canvas"])
    add_mckinsey_chrome(slide, title, subtitle, steps, active_step, footer_left, footer_right, theme, dark=False)

    mx = 0.38
    # LEFT: 4 numbered Georgia 'Temuan' blocks separated by thin horizontal hairlines
    lx, lw = mx, 6.26
    top_y, avail_h = 1.28, 5.76
    n = max(len(findings[:4]), 1)
    rh = avail_h / n
    for i, f in enumerate(findings[:4]):
        ry = top_y + i * rh
        if i > 0:
            add_line(slide, lx, ry, lx + lw, ry, color="#CBD5E1", pt=0.7)
        # Left serif label
        _, lbl = add_textbox(slide, lx, ry + 0.14, 1.12, 0.38, margin_lr=0)
        add_rich_paragraph(lbl, f"Temuan {i + 1}", theme, font_pt=11.0, base_color=theme.get("royal", "#1D4ED8"), bold_base=True, font_name=theme.get("font_display", SERIF_FONT), first=True)
        # Right bold thesis + dense bullet
        _, btf = add_textbox(slide, lx + 1.16, ry + 0.10, lw - 1.22, rh - 0.18, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
        add_rich_paragraph(btf, f["thesis"], theme, font_pt=8.7, base_color=theme["primary"], bold_base=True, space_after_pt=3, line_spacing=1.16, first=True)
        for b in f.get("bullets", [])[:2]:
            add_rich_paragraph(btf, f"▪  {b}", theme, font_pt=7.7, base_color="#334155", line_spacing=1.18, space_after_pt=1.5, first=False)

    # Vertical dashed divider + black '>' connector
    div_x = 6.84
    add_line(slide, div_x, 1.28, div_x, 7.04, color="#CBD5E1", pt=0.9, dash="dash")
    add_circle_arrow(slide, div_x, 4.02, diameter=0.32, bg="#0F172A", fg="#FFFFFF")

    # RIGHT: 4x4 Shaded Heatmap Matrix + compact 4x4 legend grid below
    rx = 7.12
    rw = SLIDE_W - mx - rx
    _add_picture_fit(slide, matrix_chart_path, rx, 1.28, rw, 4.18)

    # Compact legend grid (4 cols)
    leg_y = 5.58
    add_line(slide, rx, leg_y - 0.06, rx + rw, leg_y - 0.06, color="#CBD5E1", pt=0.65)
    ncols = 4
    nl = len(legend_items)
    nrows = math.ceil(nl / ncols) if nl else 1
    lcw = rw / ncols
    lrh = 1.40 / max(nrows, 1)
    for idx, (code, label, col) in enumerate(legend_items):
        r = idx // ncols
        c = idx % ncols
        ix = rx + c * lcw + 0.02
        iy = leg_y + r * lrh + 0.03
        dot = add_rect(slide, ix, iy + lrh / 2 - 0.14, 0.24, 0.24, fill_color=col, shape_type=MSO_SHAPE.OVAL)
        set_shape_text(dot, code, theme, font_pt=5.8, color="#FFFFFF", bold=True, margin_lr=0, margin_tb=0)
        _, ltf = add_textbox(slide, ix + 0.28, iy, lcw - 0.32, lrh - 0.04, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
        add_rich_paragraph(ltf, label, theme, font_pt=6.3, base_color="#334155", line_spacing=1.08, first=True)
    return slide


def build_mckinsey_chart_timeline(
    prs: Presentation,
    theme: dict[str, str],
    title: str,
    subtitle: str,
    steps: list[str],
    active_step: str,
    chart_path: str,
    timeline_title: str,
    stages: list[tuple[str, str]],
    footer_left: str,
    footer_right: str,
):
    """v2 Layout 6: Full-width Dual Time-Series Chart + 7-Stage Gradient Timeline (@afirido Slide 5)."""
    slide = _mc_bg(prs, theme["canvas"])
    add_mckinsey_chrome(slide, title, subtitle, steps, active_step, footer_left, footer_right, theme, dark=False)

    mx = 0.38
    cw = SLIDE_W - 2 * mx

    # Top half: wide dual time-series line chart
    _add_picture_fit(slide, chart_path, mx, 1.22, cw, 2.74)

    # Crisp divider between chart & timeline
    add_line(slide, mx, 4.04, mx + cw, 4.04, color="#CBD5E1", pt=0.8)

    # Bottom half: Georgia subheader + 7-stage gradient pill timeline + bordered milestone cards
    _, th = add_textbox(slide, mx, 4.10, cw, 0.34, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(th, timeline_title, theme, font_pt=12.5, base_color=theme["primary"], bold_base=True, font_name=theme.get("font_display", SERIF_FONT), first=True)

    ns = max(len(stages), 1)
    gap = 0.12
    sw = (cw - gap * (ns - 1)) / ns
    pill_y, pill_h = 4.56, 0.44
    track_y = 5.18
    card_y, card_h = 5.44, 1.56
    grad_colors = ["#0B1E3B", "#123466", "#1D4ED8", "#2563EB", "#3B82F6", "#0284C7", "#38BDF8"]

    # Continuous horizontal timeline track behind nodes
    add_line(slide, mx + sw / 2, track_y, mx + (ns - 1) * (sw + gap) + sw / 2, track_y, color="#94A3B8", pt=1.8)

    for i, stage_item in enumerate(stages):
        if len(stage_item) == 3:
            period, desc, output_tag = stage_item
        else:
            period, desc = stage_item
            output_tag = None
        sx = mx + i * (sw + gap)
        col = grad_colors[i % len(grad_colors)]
        pill = add_rect(slide, sx, pill_y, sw, pill_h, fill_color=col, rounded=True, radius=0.35)
        set_shape_text(pill, period, theme, font_pt=7.7, color="#FFFFFF", bold=True, margin_lr=0.04)

        # Node dot + downward stem
        cx_dot = sx + sw / 2
        add_line(slide, cx_dot, pill_y + pill_h, cx_dot, card_y, color=col, pt=1.15)
        add_rect(slide, cx_dot - 0.085, track_y - 0.085, 0.17, 0.17, fill_color=col, line_color="#FFFFFF", line_pt=1.5, shape_type=MSO_SHAPE.OVAL)

        # Bordered white milestone card
        add_rect(slide, sx, card_y, sw, card_h, fill_color="#FFFFFF", line_color="#CBD5E1", line_pt=0.85, rounded=True, radius=0.06)
        add_rect(slide, sx, card_y, sw, 0.055, fill_color=col)
        text_h = card_h - (0.58 if output_tag else 0.18)
        _, dtf = add_textbox(slide, sx + 0.10, card_y + 0.12, sw - 0.20, text_h, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE if not output_tag else MSO_ANCHOR.TOP)
        add_rich_paragraph(dtf, desc, theme, font_pt=7.5, base_color=theme["text"], line_spacing=1.20, first=True)
        if output_tag:
            add_rect(slide, sx + 0.08, card_y + card_h - 0.44, sw - 0.16, 0.34, fill_color=theme["primary_soft"], line_color="#BFDBFE", line_pt=0.65, rounded=True, radius=0.14)
            _, otf = add_textbox(slide, sx + 0.12, card_y + card_h - 0.43, sw - 0.24, 0.32, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
            add_rich_paragraph(otf, f"**Luaran:** {output_tag}", theme, font_pt=6.3, base_color=theme["primary"], align=PP_ALIGN.CENTER, line_spacing=1.08, first=True)
    return slide


def build_mckinsey_split_dark_charts(
    prs: Presentation,
    theme: dict[str, str],
    left_title: str,
    blocks: list[dict],
    right_active_pill: str,
    top_chart_path: str,
    method_note: str,
    bottom_chart_path: str,
    footer_left: str,
    footer_right: str,
):
    """v2 Layout 7: 50/50 Dark-Navy Synthesis Left + Dual Horizontal Bar Charts Right (@afirido Slide 6)."""
    dark_bg = theme.get("dark_bg", "#0B1E3B")
    sky = theme.get("sky", "#38BDF8")
    dark_bd = theme.get("dark_border", "#284B82")

    slide = _mc_bg(prs, "#FFFFFF")
    split_x = 6.20
    # Left full-height dark navy panel
    add_rect(slide, 0, 0, split_x, SLIDE_H, fill_color=dark_bg)
    add_rect(slide, split_x - 0.06, 0, 0.06, SLIDE_H, fill_color=sky)

    # Left Georgia Title
    _, ttf = add_textbox(slide, 0.44, 0.46, split_x - 0.90, 0.94, margin_lr=0, anchor=MSO_ANCHOR.TOP)
    add_rich_paragraph(ttf, left_title, theme, font_pt=18.2, base_color="#FFFFFF", bold_base=True, font_name=theme.get("font_display", SERIF_FONT), line_spacing=1.20, first=True, letter_spacing=-25)
    add_line(slide, 0.44, 1.54, split_x - 0.44, 1.54, color=dark_bd, pt=0.85)

    # Two dense synthesis blocks with blue circular icon medallions + bullets
    by = 1.78
    bh = 2.48
    for idx, blk in enumerate(blocks[:2]):
        if idx > 0:
            add_line(slide, 0.44, by - 0.14, split_x - 0.44, by - 0.14, color=dark_bd, pt=0.75, dash="dash")
        mp = blk.get("medallion_path")
        if mp and Path(mp).exists():
            slide.shapes.add_picture(mp, Inches(0.44), Inches(by + 0.06), width=Inches(0.60))
        _, htf = add_textbox(slide, 1.18, by, split_x - 1.62, 0.62, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
        add_rich_paragraph(htf, blk["heading"], theme, font_pt=11.0, base_color=sky, bold_base=True, font_name=theme.get("font_display", SERIF_FONT), line_spacing=1.15, first=True)

        _, btf = add_textbox(slide, 0.48, by + 0.72, split_x - 0.94, bh - 0.76, margin_lr=0, anchor=MSO_ANCHOR.TOP)
        for bi, b in enumerate(blk.get("bullets", [])[:3]):
            add_rich_paragraph(btf, f"•  {b}", theme, font_pt=8.4, base_color="#E2E8F0", line_spacing=1.22, space_after_pt=6.0, first=(bi == 0))
        by += bh + 0.24

    # Left bottom footer
    add_line(slide, 0.44, 7.06, split_x - 0.44, 7.06, color=dark_bd, pt=0.65)
    _, fl = add_textbox(slide, 0.44, 7.11, split_x - 0.88, 0.26, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(fl, footer_left, theme, font_pt=6.4, base_color="#94A3B8", first=True)

    # RIGHT: white side with active pill + 2 stacked horizontal grouped bar charts + method note
    rx = split_x + 0.30
    rw = SLIDE_W - 0.36 - rx
    ap = add_rect(slide, SLIDE_W - 0.36 - 1.48, 0.22, 1.48, 0.26, fill_color=theme["primary"], rounded=True, radius=0.45)
    set_shape_text(ap, right_active_pill.upper(), theme, font_pt=6.5, color="#FFFFFF", bold=True, margin_lr=0.02)

    _add_picture_fit(slide, top_chart_path, rx, 0.62, rw, 2.55)

    # Methodological Keterangan box between charts
    add_rect(slide, rx, 3.24, rw, 0.56, fill_color=theme["surface"], line_color="#CBD5E1", line_pt=0.75)
    add_rect(slide, rx, 3.24, 0.055, 0.56, fill_color=theme.get("royal", "#1D4ED8"))
    _, mtf = add_textbox(slide, rx + 0.16, 3.28, rw - 0.26, 0.48, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(mtf, method_note, theme, font_pt=7.2, base_color="#334155", line_spacing=1.18, first=True)

    _add_picture_fit(slide, bottom_chart_path, rx, 3.92, rw, 2.98)

    # Right bottom footer
    add_line(slide, rx, 7.06, rx + rw, 7.06, color="#CBD5E1", pt=0.65)
    _, fr = add_textbox(slide, rx, 7.11, rw, 0.26, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(fr, footer_right, theme, font_pt=6.5, base_color="#64748B", bold_base=True, align=PP_ALIGN.RIGHT, first=True)
    return slide


def build_executive_dense_overview(
    prs: Presentation,
    theme: dict[str, str],
    title: str,
    subtitle: str,
    steps: list[str],
    active_step: str,
    overview_text: str,
    trio_cols: list[dict],
    process_steps: list[dict],
    callout_text: str,
    kpi_strip: list[tuple[str, str]],
    donut_chart_path: str,
    pie_chart_path: str,
    pie_title: str,
    pdca_rows: list[list[str]],
    footer_left: str,
    footer_right: str,
):
    """v2 Layout 8: Ultra-dense 4-Module Executive Brief (modeled on United Tractors slides)."""
    accent = theme.get("accent", "#F59E0B")
    accent_soft = theme.get("accent_soft", "#FEF3C7")

    slide = _mc_bg(prs, theme["canvas"])
    add_mckinsey_chrome(slide, title, subtitle, steps, active_step, footer_left, footer_right, theme, dark=False)

    mx = 0.38
    # Split vertically: Left 53% | Right 45%
    lx, lw = mx, 6.60
    rx, rw = mx + lw + 0.26, SLIDE_W - mx - (mx + lw + 0.26)
    add_line(slide, lx + lw + 0.13, 1.24, lx + lw + 0.13, 7.08, color="#CBD5E1", pt=0.8)

    # ---------------- TOP-LEFT: Overview box + 3-col Existing | Method | Outcome ----------------
    add_rect(slide, lx, 1.26, lw, 0.72, fill_color="#F8FAFC", line_color=theme["primary"], line_pt=0.8)
    add_rect(slide, lx, 1.26, 0.06, 0.72, fill_color=accent)
    _, ov_tf = add_textbox(slide, lx + 0.16, 1.30, lw - 0.26, 0.64, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(ov_tf, overview_text, theme, font_pt=7.5, base_color=theme["text"], line_spacing=1.18, first=True)

    # 3-column transformation strip
    ty = 2.08
    t_gap = 0.10
    tc_w = (lw - 2 * t_gap) / 3.0
    th_hdr = 0.24
    th_body = 2.18
    for ci, col in enumerate(trio_cols[:3]):
        cx = lx + ci * (tc_w + t_gap)
        hcol = theme["primary"] if ci == 0 else (accent if ci == 1 else theme.get("royal", "#1D4ED8"))
        hfg = "#FFFFFF" if ci != 1 else theme["primary"]
        hdr = add_rect(slide, cx, ty, tc_w, th_hdr, fill_color=hcol)
        set_shape_text(hdr, col["header"].upper(), theme, font_pt=6.7, color=hfg, bold=True, margin_lr=0.02, margin_tb=0)
        add_rect(slide, cx, ty + th_hdr, tc_w, th_body, fill_color="#FFFFFF", line_color="#CBD5E1", line_pt=0.75)

        items = col.get("items", [])[:3]
        ih = (th_body - 0.10) / max(len(items), 1)
        for ii, it in enumerate(items):
            iy = ty + th_hdr + 0.05 + ii * ih
            ip = it.get("icon_path")
            tx = cx + 0.08
            if ip and Path(ip).exists():
                slide.shapes.add_picture(ip, Inches(cx + 0.07), Inches(iy + ih / 2 - 0.16), width=Inches(0.32))
                tx = cx + 0.44
            _, itf = add_textbox(slide, tx, iy + 0.02, cx + tc_w - tx - 0.06, ih - 0.04, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
            add_rich_paragraph(itf, it["title"], theme, font_pt=6.7, base_color=theme["primary"], bold_base=True, space_after_pt=1, first=True)
            add_rich_paragraph(itf, it["desc"], theme, font_pt=6.2, base_color="#475569", line_spacing=1.10, first=False)

    # ---------------- BOTTOM-LEFT: 6-step numbered process grid + Amber callout ----------------
    _, plbl = add_textbox(slide, lx, 4.58, lw, 0.22, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(plbl, "ALUR EKSEKUSI & VALIDASI (6 LANGKAH)", theme, font_pt=7.2, base_color=theme["primary"], bold_base=True, first=True)

    gx_w = 4.56
    bw3 = (gx_w - 0.14) / 3.0
    bh2 = 1.02
    gy0 = 4.84
    for idx, ps in enumerate(process_steps[:6]):
        r, c = idx // 3, idx % 3
        bx = lx + c * (bw3 + 0.07)
        by = gy0 + r * (bh2 + 0.08)
        add_rect(slide, bx, by, bw3, bh2, fill_color="#FFFFFF", line_color="#94A3B8", line_pt=0.8)
        num = add_rect(slide, bx + 0.06, by + 0.06, 0.24, 0.24, fill_color=theme["primary"])
        set_shape_text(num, str(idx + 1), theme, font_pt=7.2, color="#FFFFFF", bold=True, margin_lr=0, margin_tb=0)
        ip = ps.get("icon_path")
        if ip and Path(ip).exists():
            slide.shapes.add_picture(ip, Inches(bx + bw3 / 2 - 0.16), Inches(by + 0.12), width=Inches(0.32))
        _, btf = add_textbox(slide, bx + 0.06, by + 0.48, bw3 - 0.12, 0.48, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
        add_rich_paragraph(btf, ps["label"], theme, font_pt=6.4, base_color=theme["primary"], bold_base=True, align=PP_ALIGN.CENTER, line_spacing=1.08, first=True)

    # Highlighted Amber Synthesis Callout Box beside 6-step grid
    ax_c = lx + gx_w + 0.12
    aw_c = lw - gx_w - 0.12
    add_rect(slide, ax_c, gy0, aw_c, 2 * bh2 + 0.08, fill_color=accent_soft, line_color=accent, line_pt=1.15)
    add_rect(slide, ax_c, gy0, aw_c, 0.26, fill_color=accent)
    _, ah_tf = add_textbox(slide, ax_c + 0.08, gy0 + 0.02, aw_c - 0.16, 0.22, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(ah_tf, "NILAI TAMBAH UTAMA", theme, font_pt=6.4, base_color=theme["primary"], bold_base=True, align=PP_ALIGN.CENTER, first=True)
    _, atf = add_textbox(slide, ax_c + 0.12, gy0 + 0.34, aw_c - 0.24, 2 * bh2 - 0.36, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(atf, callout_text, theme, font_pt=7.2, base_color=theme["primary"], line_spacing=1.20, first=True)

    # ---------------- TOP-RIGHT: KPI Strip + Donut Gauge + Pie Breakdown ----------------
    ky = 1.26
    add_rect(slide, rx, ky, rw, 1.04, fill_color=theme["surface"], line_color="#CBD5E1", line_pt=0.8)
    kw_slot = (rw - 1.20) / max(len(kpi_strip[:2]), 1)
    for ki, (kval, klbl) in enumerate(kpi_strip[:2]):
        kx = rx + 0.10 + ki * kw_slot
        if ki > 0:
            add_line(slide, kx - 0.05, ky + 0.16, kx - 0.05, ky + 0.88, color="#CBD5E1", pt=0.7)
        _, ktf = add_textbox(slide, kx, ky + 0.10, kw_slot - 0.12, 0.84, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
        add_rich_paragraph(ktf, klbl.upper(), theme, font_pt=6.1, base_color="#64748B", bold_base=True, align=PP_ALIGN.CENTER, space_after_pt=2, first=True)
        add_rich_paragraph(ktf, kval, theme, font_pt=17.0, base_color=theme["primary"], bold_base=True, font_name=theme.get("font_display", SERIF_FONT), align=PP_ALIGN.CENTER, first=False)
    _add_picture_fit(slide, donut_chart_path, rx + rw - 1.08, ky + 0.06, 0.96, 0.92)

    # Pie breakdown box
    py = 2.40
    add_rect(slide, rx, py, rw, 1.72, fill_color="#FFFFFF", line_color="#CBD5E1", line_pt=0.8)
    add_rect(slide, rx, py, rw, 0.24, fill_color=theme["primary"])
    _, pht = add_textbox(slide, rx + 0.10, py + 0.02, rw - 0.20, 0.20, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(pht, pie_title.upper(), theme, font_pt=6.7, base_color="#FFFFFF", bold_base=True, first=True)
    _add_picture_fit(slide, pie_chart_path, rx + 0.08, py + 0.28, rw - 0.16, 1.38)

    # ---------------- BOTTOM-RIGHT: 6-row PDCA Action Table (Amber Header) ----------------
    _, pd_lbl = add_textbox(slide, rx, 4.22, rw, 0.24, margin_lr=0, anchor=MSO_ANCHOR.MIDDLE)
    add_rich_paragraph(pd_lbl, "PDCA — RENCANA VALIDASI & MITIGASI RISIKO", theme, font_pt=7.5, base_color=theme["primary"], bold_base=True, font_name=theme.get("font_display", SERIF_FONT), first=True)

    pd_cols = ["No", "Kategori", "Identifikasi Masalah / Risiko", "Tindakan Korektif", "PIC"]
    pd_w = [0.36, 0.98, 1.88, 1.90, 0.62]
    n_r = len(pdca_rows) + 1
    t_shape = slide.shapes.add_table(n_r, 5, Inches(rx), Inches(4.50), Inches(rw), Inches(2.52))
    tbl = t_shape.table
    tblPr = tbl._tbl.tblPr
    for attr in ("bandRow", "firstRow", "bandCol", "lastCol"):
        tblPr.set(attr, "0")
    sc = rw / sum(pd_w)
    for j, w0 in enumerate(pd_w):
        tbl.columns[j].width = Inches(w0 * sc)

    tbl.rows[0].height = Inches(0.30)
    for j, cname in enumerate(pd_cols):
        cell = tbl.cell(0, j)
        cell.fill.solid()
        cell.fill.fore_color.rgb = rgb(accent)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = cell.margin_right = Inches(0.04)
        cell.margin_top = cell.margin_bottom = Inches(0.02)
        _set_cell_borders_mc(cell, top=theme["primary"], bottom=theme["primary"], left="#E2E8F0", right="#E2E8F0", w_emu=9525)
        add_rich_paragraph(cell.text_frame, cname, theme, font_pt=6.4, base_color=theme["primary"], bold_base=True, align=PP_ALIGN.CENTER if j in (0, 4) else PP_ALIGN.LEFT, first=True)

    drh = (2.52 - 0.30) / max(len(pdca_rows), 1)
    for i, rdata in enumerate(pdca_rows):
        tbl.rows[i + 1].height = Inches(drh)
        bg = "#FFFFFF" if i % 2 == 0 else "#F8FAFC"
        for j, val in enumerate(rdata[:5]):
            cell = tbl.cell(i + 1, j)
            cell.fill.solid()
            cell.fill.fore_color.rgb = rgb(bg)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = cell.margin_right = Inches(0.04)
            cell.margin_top = cell.margin_bottom = Inches(0.02)
            _set_cell_borders_mc(cell, bottom="#CBD5E1", left="#E2E8F0", right="#E2E8F0", w_emu=6350)
            add_rich_paragraph(
                cell.text_frame, val, theme,
                font_pt=6.1, base_color=theme["primary"] if j in (0, 1) else "#334155",
                bold_base=(j in (0, 1)), align=PP_ALIGN.CENTER if j in (0, 4) else PP_ALIGN.LEFT,
                line_spacing=1.08, first=True,
            )
    return slide
