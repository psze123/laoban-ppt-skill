#!/usr/bin/env python3
"""Reusable python-pptx building blocks for laoban-ppt-skill.

Guarantees:
- 16:9 widescreen (13.333 x 7.500 in)
- Dual font XML on every non-empty run (a:latin + a:ea="Microsoft YaHei")
- CJK line-break rules (eaLnBrk="1", latinLnBrk="0") on every paragraph
- Inline emphasis parsing: **key point** (bold + theme emphasis color) and !!alert!! (bold + alert color)
- Traditional medical conference master components (THEME_CONFERENCE_CLASSIC, section dividers,
  clean ruled academic outline, solid-header tables, top-right section labels, YaHei bold auto-fit footers)
- True locked slide background (<p:bg><p:bgPr><a:blipFill> or solidFill)
- Proper Office tcPr border ordering for crisp academic tables
- Strict aspect-ratio image fitting (zero inner cropping, optional subtle border)
- Zero default Office shadows
- Safe saving that never fails catastrophically if the target PPTX is open
"""

from __future__ import annotations

import datetime
import re
from pathlib import Path
from typing import Any, Sequence

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt


SLIDE_W_IN = 13.333
SLIDE_H_IN = 7.500
INLINE_TOKEN_RE = re.compile(r"(\*\*.*?\*\*|!!.*?!!)")


def rgb(hex_str: str) -> RGBColor:
    hx = hex_str.lstrip("#")
    return RGBColor(int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16))


THEME_CONFERENCE_CLASSIC: dict[str, Any] = {
    "name": "THEME_CONFERENCE_CLASSIC",
    "is_dark": False,
    "solid_header": True,
    "bg": rgb("#FFFFFF"),
    "bg_hex": "#FFFFFF",
    "title": rgb("#162D4C"),
    "title_hex": "#162D4C",
    "text": rgb("#1F2937"),
    "text_hex": "#1F2937",
    "bold_text": rgb("#162D4C"),
    "bold_text_hex": "#162D4C",
    "muted": rgb("#4B5563"),
    "muted_hex": "#4B5563",
    "accent": rgb("#4A6B8A"),
    "accent_hex": "#4A6B8A",
    "alert": rgb("#8B2635"),
    "alert_hex": "#8B2635",
    "line": rgb("#CBD5E1"),
    "line_hex": "#CBD5E1",
    "table_rule": rgb("#162D4C"),
    "table_head_bg": rgb("#162D4C"),
    "table_head_text": rgb("#FFFFFF"),
    "table_alt_bg": rgb("#F4F7FA"),
    "img_border": rgb("#CBD5E1"),
    "node_fill": rgb("#F4F7FA"),
    "node_border": rgb("#162D4C"),
    "chart_colors": ["#162D4C", "#4A6B8A", "#94A3B8", "#8B2635"],
}

THEME_WHITE: dict[str, Any] = {
    "name": "THEME_WHITE",
    "is_dark": False,
    "solid_header": False,
    "bg": rgb("#FFFFFF"),
    "bg_hex": "#FFFFFF",
    "title": rgb("#1B365D"),
    "title_hex": "#1B365D",
    "text": rgb("#1F2937"),
    "text_hex": "#1F2937",
    "bold_text": rgb("#1B365D"),
    "bold_text_hex": "#1B365D",
    "muted": rgb("#4B5563"),
    "muted_hex": "#4B5563",
    "accent": rgb("#1E4E79"),
    "accent_hex": "#1E4E79",
    "alert": rgb("#B91C1C"),
    "alert_hex": "#B91C1C",
    "line": rgb("#D1D5DB"),
    "line_hex": "#D1D5DB",
    "table_rule": rgb("#1B365D"),
    "table_head_bg": rgb("#F3F6FA"),
    "table_head_text": rgb("#1B365D"),
    "table_alt_bg": None,
    "img_border": rgb("#D1D5DB"),
    "node_fill": rgb("#F8FAFC"),
    "node_border": rgb("#1B365D"),
    "chart_colors": ["#1B365D", "#3B719F", "#94A3B8", "#B91C1C"],
}

THEME_STARFIELD_A: dict[str, Any] = {
    "name": "THEME_STARFIELD_A",
    "is_dark": True,
    "solid_header": False,
    "bg": rgb("#071022"),
    "bg_hex": "#071022",
    "title": rgb("#FFFFFF"),
    "title_hex": "#FFFFFF",
    "text": rgb("#DCE4EE"),
    "text_hex": "#DCE4EE",
    "bold_text": rgb("#FFFFFF"),
    "bold_text_hex": "#FFFFFF",
    "muted": rgb("#B4C2D4"),
    "muted_hex": "#B4C2D4",
    "accent": rgb("#FFFFFF"),
    "accent_hex": "#FFFFFF",
    "alert": rgb("#F2A7AD"),
    "alert_hex": "#F2A7AD",
    "line": rgb("#6B82A3"),
    "line_hex": "#6B82A3",
    "table_rule": rgb("#CBD5E1"),
    "table_head_bg": None,  # Transparent three-line table
    "table_head_text": rgb("#FFFFFF"),
    "table_alt_bg": None,
    "img_border": rgb("#6B82A3"),
    "node_fill": rgb("#10203A"),
    "node_border": rgb("#CBD5E1"),
    "chart_colors": ["#FFFFFF", "#93C5FD", "#CBD5E1", "#F2A7AD"],
}

THEME_SLATE: dict[str, Any] = {
    "name": "THEME_SLATE",
    "is_dark": True,
    "solid_header": False,
    "bg": rgb("#0F1B2D"),
    "bg_hex": "#0F1B2D",
    "title": rgb("#FFFFFF"),
    "title_hex": "#FFFFFF",
    "text": rgb("#E2E8F0"),
    "text_hex": "#E2E8F0",
    "bold_text": rgb("#FFFFFF"),
    "bold_text_hex": "#FFFFFF",
    "muted": rgb("#94A3B8"),
    "muted_hex": "#94A3B8",
    "accent": rgb("#93C5FD"),
    "accent_hex": "#93C5FD",
    "alert": rgb("#F2A7AD"),
    "alert_hex": "#F2A7AD",
    "line": rgb("#334155"),
    "line_hex": "#334155",
    "table_rule": rgb("#94A3B8"),
    "table_head_bg": rgb("#1B2E47"),
    "table_head_text": rgb("#FFFFFF"),
    "table_alt_bg": None,
    "img_border": rgb("#475569"),
    "node_fill": rgb("#1B2E47"),
    "node_border": rgb("#94A3B8"),
    "chart_colors": ["#FFFFFF", "#93C5FD", "#CBD5E1", "#F2A7AD"],
}


def configure_matplotlib(theme: dict[str, Any] = THEME_CONFERENCE_CLASSIC) -> None:
    """Configure matplotlib defaults for 300 dpi transparent statistical charts.

    Note: Per visual-de-ai-spec, reserve matplotlib for complex multi-series statistics
    (KM curves, longitudinal trajectories, etc.) when no journal figure is available.
    Do NOT hand-draw anatomical/surgical polygon schematics in matplotlib.
    """
    import matplotlib.pyplot as plt

    plt.rcParams["font.sans-serif"] = [
        "Microsoft YaHei",
        "PingFang SC",
        "Hiragino Sans GB",
        "Noto Sans CJK SC",
        "DejaVu Sans",
    ]
    plt.rcParams["axes.unicode_minus"] = False
    plt.rcParams["figure.dpi"] = 300
    plt.rcParams["savefig.dpi"] = 300
    plt.rcParams["savefig.transparent"] = True
    plt.rcParams["text.color"] = theme["text_hex"]
    plt.rcParams["axes.labelcolor"] = theme["text_hex"]
    plt.rcParams["xtick.color"] = theme["muted_hex"]
    plt.rcParams["ytick.color"] = theme["muted_hex"]
    plt.rcParams["axes.edgecolor"] = theme["line_hex"]


def new_widescreen_prs() -> Presentation:
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W_IN)
    prs.slide_height = Inches(SLIDE_H_IN)
    return prs


def add_blank_slide(
    prs: Presentation,
    theme: dict[str, Any] = THEME_WHITE,
    bg_image: str | Path | None = None,
):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    if bg_image is not None:
        set_slide_bg_image(slide, bg_image)
    else:
        set_slide_bg_solid(slide, theme["bg"])
    return slide


def set_slide_bg_solid(slide, color_rgb: RGBColor) -> None:
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color_rgb


def set_slide_bg_image(slide, image_path: str | Path) -> None:
    """Lock a background image directly into <p:bg><p:bgPr><a:blipFill>."""
    img_path = str(image_path)
    _, r_id = slide.part.get_or_add_image_part(img_path)

    c_sld = slide._element.cSld
    existing = c_sld.find(qn("p:bg"))
    if existing is not None:
        c_sld.remove(existing)

    p_bg = etree.Element(qn("p:bg"))
    bg_pr = etree.SubElement(p_bg, qn("p:bgPr"))
    blip_fill = etree.SubElement(bg_pr, qn("a:blipFill"), attrib={"dpi": "0", "rotWithShape": "1"})
    etree.SubElement(blip_fill, qn("a:blip"), attrib={qn("r:embed"): r_id})
    stretch = etree.SubElement(blip_fill, qn("a:stretch"))
    etree.SubElement(stretch, qn("a:fillRect"))
    etree.SubElement(bg_pr, qn("a:effectLst"))
    c_sld.insert(0, p_bg)


def set_run_fonts(run, latin: str = "Calibri", ea: str = "Microsoft YaHei") -> None:
    run.font.name = latin
    r_pr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = r_pr.find(qn(tag))
        if el is not None:
            r_pr.remove(el)
    latin_el = etree.SubElement(r_pr, qn("a:latin"))
    latin_el.set("typeface", latin)
    ea_el = etree.SubElement(r_pr, qn("a:ea"))
    ea_el.set("typeface", ea)
    cs_el = etree.SubElement(r_pr, qn("a:cs"))
    cs_el.set("typeface", latin)


def enable_cjk_line_break(paragraph) -> None:
    """Prevent orphaned CJK punctuation (，。；、）) at line starts."""
    p_pr = paragraph._p.get_or_add_pPr()
    p_pr.set("eaLnBrk", "1")
    p_pr.set("latinLnBrk", "0")
    p_pr.set("hangingPunct", "1")


def strip_office_shadows(shape) -> None:
    shape.shadow.inherit = False
    sp_pr = shape._element.spPr
    for tag in ("a:effectLst", "a:effectDag"):
        el = sp_pr.find(qn(tag))
        if el is not None:
            sp_pr.remove(el)
    etree.SubElement(sp_pr, qn("a:effectLst"))


def fill_para(
    paragraph,
    text: str,
    size_pt: float,
    color_rgb: RGBColor,
    bold: bool = False,
    italic: bool = False,
    align=PP_ALIGN.LEFT,
    line_spacing: float = 1.22,
    space_after_pt: float = 4.0,
    space_before_pt: float = 0.0,
    bold_color_rgb: RGBColor | None = None,
    alert_color_rgb: RGBColor | None = None,
    latin: str = "Calibri",
    ea: str = "Microsoft YaHei",
) -> None:
    """Populate a paragraph with inline **bold** and !!alert!! emphasis, dual fonts, and CJK rules."""
    paragraph.alignment = align
    paragraph.line_spacing = line_spacing
    paragraph.space_after = Pt(space_after_pt)
    paragraph.space_before = Pt(space_before_pt)
    enable_cjk_line_break(paragraph)

    parts = INLINE_TOKEN_RE.split(text)
    for part in parts:
        if not part:
            continue
        is_seg_bold = bold
        content = part
        seg_color = color_rgb
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            is_seg_bold = True
            content = part[2:-2]
            if bold_color_rgb is not None:
                seg_color = bold_color_rgb
        elif part.startswith("!!") and part.endswith("!!") and len(part) > 4:
            is_seg_bold = True
            content = part[2:-2]
            if alert_color_rgb is not None:
                seg_color = alert_color_rgb
            elif bold_color_rgb is not None:
                seg_color = bold_color_rgb
        run = paragraph.add_run()
        run.text = content
        run.font.size = Pt(size_pt)
        run.font.bold = is_seg_bold
        run.font.italic = italic
        run.font.color.rgb = seg_color
        set_run_fonts(run, latin=latin, ea=ea)


def add_textbox(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    lines: Sequence[str] | str | None = None,
    size_pt: float = 14.0,
    color_rgb: RGBColor | None = None,
    bold: bool = False,
    align=PP_ALIGN.LEFT,
    anchor=MSO_ANCHOR.TOP,
    line_spacing: float = 1.22,
    space_after_pt: float = 5.0,
    space_before_pt: float = 0.0,
    bold_color_rgb: RGBColor | None = None,
    alert_color_rgb: RGBColor | None = None,
    auto_bold_color: bool = True,
    latin: str = "Calibri",
    ea: str = "Microsoft YaHei",
    margin_in: float = 0.0,
    theme: dict[str, Any] = THEME_WHITE,
):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = Inches(margin_in)
    tf.margin_right = Inches(margin_in)
    tf.margin_top = Inches(margin_in)
    tf.margin_bottom = Inches(margin_in)

    if lines is not None:
        items = [lines] if isinstance(lines, str) else list(lines)
        use_color = color_rgb if color_rgb is not None else theme["text"]
        use_bold_color = (
            bold_color_rgb
            if bold_color_rgb is not None
            else (theme.get("bold_text", theme["title"]) if auto_bold_color else None)
        )
        use_alert_color = alert_color_rgb if alert_color_rgb is not None else theme["alert"]
        for idx, line in enumerate(items):
            p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
            fill_para(
                p,
                line,
                size_pt=size_pt,
                color_rgb=use_color,
                bold=bold,
                align=align,
                line_spacing=line_spacing,
                space_after_pt=space_after_pt if idx < len(items) - 1 else 0.0,
                space_before_pt=space_before_pt,
                bold_color_rgb=use_bold_color,
                alert_color_rgb=use_alert_color,
                latin=latin,
                ea=ea,
            )
    return box


def add_title(
    slide,
    title_text: str,
    theme: dict[str, Any] = THEME_WHITE,
    x: float = 0.70,
    y: float = 0.44,
    w: float = 11.93,
    h: float = 0.52,
    size_pt: float = 25.0,
    rule_below: bool = False,
    section_label: str | None = None,
    section_size_pt: float = 13.5,
    dual_accent_rule: bool = False,
):
    """Top content slide title with optional top-right current-section label and dual-tone header rule."""
    title_w = w - 2.95 if section_label else w
    box = add_textbox(
        slide,
        x,
        y,
        title_w,
        h,
        lines=title_text,
        size_pt=size_pt,
        color_rgb=theme["title"],
        bold=True,
        line_spacing=1.08,
        space_after_pt=0.0,
        theme=theme,
    )
    if section_label:
        eff_sec_pt = max(12.0, section_size_pt)
        add_textbox(
            slide,
            x + w - 2.85,
            y + 0.08,
            2.85,
            0.38,
            lines=section_label,
            size_pt=eff_sec_pt,
            color_rgb=theme["accent"],
            bold=True,
            align=PP_ALIGN.RIGHT,
            anchor=MSO_ANCHOR.MIDDLE,
            line_spacing=1.05,
            space_after_pt=0.0,
            theme=theme,
        )
    if dual_accent_rule:
        rule_y = y + h + 0.06
        add_line(slide, x, rule_y, x + w, rule_y, theme["line"], width_pt=0.75)
        add_line(slide, x, rule_y, x + 1.20, rule_y, theme["alert"], width_pt=2.25)
    elif rule_below:
        add_line(slide, x, y + h + 0.05, x + w, y + h + 0.05, theme["line"], width_pt=0.6)
    return box


def _estimate_single_line_pt(text: str, size_pt: float, bold: bool = False, latin: str = "Calibri") -> float:
    """Estimate rendered single-line width in points for CJK + Latin citation strings."""
    units = 0.0
    for ch in text:
        code = ord(ch)
        if code > 0x2E80:
            units += 1.02
        elif ch in "ilI.,;:'\"|!()[] ":
            units += 0.34
        elif ch.isupper():
            units += 0.64
        else:
            units += 0.52
    font_factor = 1.08 if latin.lower().startswith("microsoft yahei") else 1.0
    bold_factor = 1.08 if bold else 1.0
    return units * size_pt * font_factor * bold_factor


def add_citation_footer(
    slide,
    text: str,
    theme: dict[str, Any] = THEME_WHITE,
    x: float = 0.70,
    y: float = 7.06,
    w: float = 11.93,
    h: float = 0.28,
    size_pt: float = 8.0,
    bold: bool = False,
    yahei_bold: bool = False,
    latin: str = "Calibri",
    ea: str = "Microsoft YaHei",
    auto_fit: bool = True,
    min_size_pt: float = 6.2,
):
    """Single-line GB/T 7714-2015 or conference short-citation footer.

    Set ``yahei_bold=True`` for crisp projector-ready Microsoft YaHei Bold footers.
    ``auto_fit=True`` smoothly scales font size down (to ``min_size_pt``) if needed
    so bold or multi-source footers stay strictly single-line without wrapping.
    """
    use_bold = True if yahei_bold else bold
    use_latin = "Microsoft YaHei" if yahei_bold else latin
    use_ea = "Microsoft YaHei" if yahei_bold else ea
    eff_size = size_pt

    if auto_fit and text:
        max_w_pt = w * 72.0 * 0.965
        est_w = _estimate_single_line_pt(text, eff_size, bold=use_bold, latin=use_latin)
        if est_w > max_w_pt and est_w > 0:
            scaled = eff_size * (max_w_pt / est_w)
            eff_size = max(min_size_pt, round(scaled, 2))

    return add_textbox(
        slide,
        x,
        y,
        w,
        h,
        lines=text,
        size_pt=eff_size,
        color_rgb=theme["muted"],
        bold=use_bold,
        align=PP_ALIGN.LEFT,
        anchor=MSO_ANCHOR.BOTTOM,
        line_spacing=1.05,
        space_after_pt=0.0,
        auto_bold_color=False,
        latin=use_latin,
        ea=use_ea,
        theme=theme,
    )


def add_cover_slide(
    prs: Presentation,
    title_text: str,
    theme: dict[str, Any] = THEME_WHITE,
    bg_image: str | Path | None = None,
    size_pt: float = 38.0,
    subtitle: str | None = None,
    notes: str | None = None,
):
    """Clean academic cover slide (single centered title, optional minimal subtitle)."""
    slide = add_blank_slide(prs, theme=theme, bg_image=bg_image)
    title_y = 2.60 if subtitle else 2.95
    add_textbox(
        slide,
        0.70,
        title_y,
        11.93,
        1.40,
        lines=title_text,
        size_pt=size_pt,
        color_rgb=theme["title"],
        bold=True,
        align=PP_ALIGN.CENTER,
        anchor=MSO_ANCHOR.MIDDLE,
        line_spacing=1.18,
        space_after_pt=0.0,
        theme=theme,
    )
    if subtitle:
        add_line(slide, 5.55, 4.18, 7.78, 4.18, theme["alert"], width_pt=1.8)
        add_textbox(
            slide,
            1.10,
            4.38,
            11.13,
            0.55,
            lines=subtitle,
            size_pt=16.0,
            color_rgb=theme["muted"],
            bold=False,
            align=PP_ALIGN.CENTER,
            anchor=MSO_ANCHOR.TOP,
            line_spacing=1.2,
            space_after_pt=0.0,
            theme=theme,
        )
    if notes:
        set_notes(slide, notes)
    return slide


def add_academic_outline(
    prs: Presentation,
    items: Sequence[tuple[str, str] | str],
    title: str = "汇报提纲",
    theme: dict[str, Any] = THEME_CONFERENCE_CLASSIC,
    bg_image: str | Path | None = None,
    notes: str | None = None,
):
    """Clean ruled academic outline slide — zero Bento cards, zero (P3-P6) page ranges, zero ①②③ badges.

    ``items`` may be a list of ``(section_title, concise_summary)`` tuples or plain section title strings.
    """
    slide = add_blank_slide(prs, theme=theme, bg_image=bg_image)
    add_title(slide, title, theme=theme, dual_accent_rule=not theme["is_dark"], rule_below=theme["is_dark"])

    n = len(items)
    top_y = 1.48
    avail_h = 5.30
    row_h = min(0.92, avail_h / max(n, 1))
    start_y = top_y + max(0.0, (avail_h - row_h * n) / 2.0)

    for idx, item in enumerate(items, 1):
        if isinstance(item, tuple):
            sec_title, sec_desc = item
        else:
            sec_title, sec_desc = item, ""
        ry = start_y + (idx - 1) * row_h

        # Crisp section number
        add_textbox(
            slide,
            0.85,
            ry,
            0.78,
            row_h - 0.12,
            lines=f"{idx:02d}",
            size_pt=22.0,
            color_rgb=theme["alert"] if not theme["is_dark"] else theme["accent"],
            bold=True,
            align=PP_ALIGN.LEFT,
            anchor=MSO_ANCHOR.MIDDLE,
            theme=theme,
        )
        # Section heading
        add_textbox(
            slide,
            1.78,
            ry,
            4.10 if sec_desc else 10.60,
            row_h - 0.12,
            lines=sec_title,
            size_pt=17.5,
            color_rgb=theme["title"],
            bold=True,
            align=PP_ALIGN.LEFT,
            anchor=MSO_ANCHOR.MIDDLE,
            theme=theme,
        )
        # Optional one-line clinical focus
        if sec_desc:
            add_textbox(
                slide,
                6.05,
                ry,
                6.45,
                row_h - 0.12,
                lines=sec_desc,
                size_pt=14.0,
                color_rgb=theme["text"],
                bold=False,
                align=PP_ALIGN.LEFT,
                anchor=MSO_ANCHOR.MIDDLE,
                theme=theme,
            )
        if idx < n:
            add_line(slide, 0.85, ry + row_h - 0.06, 12.50, ry + row_h - 0.06, theme["line"], width_pt=0.6)

    if notes:
        set_notes(slide, notes)
    return slide


def add_section_divider(
    prs: Presentation,
    section_num: str | int,
    title: str,
    subtitle: str = "",
    theme: dict[str, Any] = THEME_CONFERENCE_CLASSIC,
    bg_image: str | Path | None = None,
    notes: str | None = None,
):
    """Traditional medical conference section divider: left deep-navy panel + right pure-white title."""
    slide = add_blank_slide(prs, theme=theme, bg_image=bg_image)
    num_str = f"{section_num:02d}" if isinstance(section_num, int) else str(section_num)

    panel_w = 4.65
    panel = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.0), Inches(0.0), Inches(panel_w), Inches(SLIDE_H_IN))
    panel.fill.solid()
    panel.fill.fore_color.rgb = theme["title"] if not theme["is_dark"] else rgb("#162D4C")
    panel.line.fill.background()
    strip_office_shadows(panel)

    # Subtle burgundy vertical edge rule
    edge = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(panel_w), Inches(0.0), Inches(0.07), Inches(SLIDE_H_IN))
    edge.fill.solid()
    edge.fill.fore_color.rgb = theme["alert"]
    edge.line.fill.background()
    strip_office_shadows(edge)

    # Large section numeral on left navy panel
    add_textbox(
        slide,
        0.55,
        2.55,
        panel_w - 1.10,
        1.65,
        lines=num_str,
        size_pt=64.0,
        color_rgb=rgb("#FFFFFF"),
        bold=True,
        align=PP_ALIGN.RIGHT,
        anchor=MSO_ANCHOR.MIDDLE,
        auto_bold_color=False,
        theme=theme,
    )
    add_line(slide, panel_w - 1.55, 4.30, panel_w - 0.55, 4.30, theme["alert"], width_pt=2.5)

    # Right pure-white section heading & concise lead
    right_x = panel_w + 0.78
    right_w = SLIDE_W_IN - right_x - 0.70
    add_textbox(
        slide,
        right_x,
        2.78 if subtitle else 3.05,
        right_w,
        1.10,
        lines=title,
        size_pt=32.0,
        color_rgb=theme["title"],
        bold=True,
        align=PP_ALIGN.LEFT,
        anchor=MSO_ANCHOR.MIDDLE,
        line_spacing=1.18,
        space_after_pt=0.0,
        theme=theme,
    )
    if subtitle:
        add_textbox(
            slide,
            right_x,
            3.98,
            right_w,
            1.15,
            lines=subtitle,
            size_pt=15.5,
            color_rgb=theme["muted"],
            bold=False,
            align=PP_ALIGN.LEFT,
            anchor=MSO_ANCHOR.TOP,
            line_spacing=1.35,
            space_after_pt=0.0,
            theme=theme,
        )

    if notes:
        set_notes(slide, notes)
    return slide


def add_key_takeaways_slide(
    prs: Presentation,
    takeaways: Sequence[str],
    theme: dict[str, Any] = THEME_WHITE,
    bg_image: str | Path | None = None,
    title: str = "核心要点",
    notes: str | None = None,
):
    """Extreme-subtraction closing slide: '核心要点' + 3 vertically centered conclusions."""
    slide = add_blank_slide(prs, theme=theme, bg_image=bg_image)
    add_title(slide, title, theme=theme, dual_accent_rule=theme.get("solid_header", False))
    formatted = [f"{i}.  {t}" for i, t in enumerate(takeaways, 1)]
    add_textbox(
        slide,
        0.90,
        1.75,
        11.53,
        4.60,
        lines=formatted,
        size_pt=17.5,
        color_rgb=theme["text"],
        bold=False,
        bold_color_rgb=theme.get("bold_text", theme["title"]),
        alert_color_rgb=theme["alert"],
        anchor=MSO_ANCHOR.MIDDLE,
        line_spacing=1.42,
        space_after_pt=20.0,
        theme=theme,
    )
    if notes:
        set_notes(slide, notes)
    return slide


def add_line(
    slide,
    x1: float,
    y1: float,
    x2: float,
    y2: float,
    color_rgb: RGBColor,
    width_pt: float = 0.75,
):
    connector = slide.shapes.add_connector(1, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    connector.line.color.rgb = color_rgb
    connector.line.width = Pt(width_pt)
    strip_office_shadows(connector)
    return connector


def add_picture_fit(
    slide,
    image_path: str | Path,
    x: float,
    y: float,
    w: float,
    h: float,
    border_rgb: RGBColor | None = None,
    border_pt: float = 0.6,
    align_x: str = "center",
    align_y: str = "center",
):
    """Insert an image strictly preserving aspect ratio with zero inner cropping."""
    img_path = str(image_path)
    with Image.open(img_path) as im:
        iw, ih = im.size
    ratio = iw / ih
    box_ratio = w / h

    if ratio >= box_ratio:
        draw_w = w
        draw_h = w / ratio
    else:
        draw_h = h
        draw_w = h * ratio

    if align_x == "left":
        dx = x
    elif align_x == "right":
        dx = x + (w - draw_w)
    else:
        dx = x + (w - draw_w) / 2.0

    if align_y == "top":
        dy = y
    elif align_y == "bottom":
        dy = y + (h - draw_h)
    else:
        dy = y + (h - draw_h) / 2.0

    pic = slide.shapes.add_picture(img_path, Inches(dx), Inches(dy), Inches(draw_w), Inches(draw_h))
    if border_rgb is not None:
        pic.line.color.rgb = border_rgb
        pic.line.width = Pt(border_pt)
    else:
        pic.line.fill.background()
    strip_office_shadows(pic)
    return pic, (dx, dy, draw_w, draw_h)


def _set_cell_borders(
    cell,
    top: tuple[RGBColor, float] | None = None,
    bottom: tuple[RGBColor, float] | None = None,
    left: tuple[RGBColor, float] | None = None,
    right: tuple[RGBColor, float] | None = None,
    fill_rgb: RGBColor | None = None,
) -> None:
    """Insert a:lnL/R/T/B BEFORE fill elements in tcPr so Office honors academic table rules."""
    tc_pr = cell._tc.get_or_add_tcPr()
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB", "a:solidFill", "a:noFill"):
        el = tc_pr.find(qn(tag))
        if el is not None:
            tc_pr.remove(el)

    specs = [("a:lnL", left), ("a:lnR", right), ("a:lnT", top), ("a:lnB", bottom)]
    for idx, (tag, spec) in enumerate(specs):
        ln = etree.Element(qn(tag))
        if spec is None:
            etree.SubElement(ln, qn("a:noFill"))
        else:
            col, width_pt = spec
            ln.set("w", str(int(round(width_pt * 12700))))
            ln.set("cap", "flat")
            ln.set("cmpd", "sng")
            ln.set("algn", "ctr")
            sf = etree.SubElement(ln, qn("a:solidFill"))
            etree.SubElement(sf, qn("a:srgbClr"), attrib={"val": str(col)})
        tc_pr.insert(idx, ln)

    if fill_rgb is None:
        tc_pr.insert(4, etree.Element(qn("a:noFill")))
    else:
        sf = etree.Element(qn("a:solidFill"))
        etree.SubElement(sf, qn("a:srgbClr"), attrib={"val": str(fill_rgb)})
        tc_pr.insert(4, sf)


def add_three_line_table(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    headers: Sequence[str],
    rows: Sequence[Sequence[str]],
    col_widths: Sequence[float] | None = None,
    row_heights: Sequence[float] | None = None,
    col_aligns: Sequence[Any] | None = None,
    theme: dict[str, Any] = THEME_WHITE,
    font_size_pt: float = 12.0,
    header_size_pt: float = 12.5,
    highlight_cells: dict[tuple[int, int], RGBColor] | None = None,
    alert_cells: set[tuple[int, int]] | None = None,
    solid_header: bool | None = None,
):
    """Create a native editable PowerPoint academic table (classic three-line or solid navy header)."""
    n_rows = 1 + len(rows)
    n_cols = len(headers)
    tbl_shape = slide.shapes.add_table(n_rows, n_cols, Inches(x), Inches(y), Inches(w), Inches(h))
    tbl = tbl_shape.table

    # Disable PowerPoint built-in table style banding/grid overrides
    tbl_pr = tbl._tbl.tblPr
    for attr in ("bandRow", "bandCol", "firstRow", "lastRow", "firstCol", "lastCol"):
        tbl_pr.set(attr, "0")

    if col_widths is not None:
        for c_idx, cw in enumerate(col_widths):
            tbl.columns[c_idx].width = Inches(cw)
    if row_heights is not None:
        for r_idx, rh in enumerate(row_heights):
            tbl.rows[r_idx].height = Inches(rh)

    use_solid = theme.get("solid_header", False) if solid_header is None else solid_header
    rule_col = theme["table_rule"]
    sub_line = theme["line"]
    if use_solid:
        head_bg = theme["title"] if not theme["is_dark"] else (theme["table_head_bg"] or rgb("#1B2E47"))
        head_text_col = rgb("#FFFFFF")
        alt_bg = theme.get("table_alt_bg") or (rgb("#F4F7FA") if not theme["is_dark"] else None)
    else:
        head_bg = theme["table_head_bg"]
        head_text_col = theme.get("table_head_text", theme["title"])
        alt_bg = theme.get("table_alt_bg")

    hl = dict(highlight_cells or {})
    for rc in alert_cells or set():
        hl.setdefault(rc, theme["alert"])

    for c_idx, head in enumerate(headers):
        cell = tbl.cell(0, c_idx)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = Inches(0.08)
        cell.margin_right = Inches(0.08)
        cell.margin_top = Inches(0.05)
        cell.margin_bottom = Inches(0.05)
        _set_cell_borders(
            cell,
            top=(rule_col, 1.4),
            bottom=(rule_col, 0.8),
            fill_rgb=head_bg,
        )
        p = cell.text_frame.paragraphs[0]
        align = col_aligns[c_idx] if col_aligns else PP_ALIGN.LEFT
        fill_para(
            p,
            head,
            size_pt=header_size_pt,
            color_rgb=head_text_col,
            bold=True,
            align=align,
            line_spacing=1.12,
            space_after_pt=0.0,
        )

    for r_i, row in enumerate(rows):
        r_idx = r_i + 1
        is_last = r_idx == n_rows - 1
        row_bg = alt_bg if (alt_bg is not None and r_i % 2 == 1) else None
        for c_idx, val in enumerate(row):
            cell = tbl.cell(r_idx, c_idx)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.08)
            cell.margin_right = Inches(0.08)
            cell.margin_top = Inches(0.05)
            cell.margin_bottom = Inches(0.05)
            _set_cell_borders(
                cell,
                bottom=(rule_col, 1.4) if is_last else (sub_line, 0.45),
                fill_rgb=row_bg,
            )
            p = cell.text_frame.paragraphs[0]
            align = col_aligns[c_idx] if col_aligns else PP_ALIGN.LEFT
            text_color = hl.get((r_i, c_idx), theme["text"])
            fill_para(
                p,
                val,
                size_pt=font_size_pt,
                color_rgb=text_color,
                bold=(r_i, c_idx) in hl,
                bold_color_rgb=theme.get("bold_text", theme["title"]),
                alert_color_rgb=theme["alert"],
                align=align,
                line_spacing=1.15,
                space_after_pt=0.0,
            )

    return tbl_shape


def add_flow_node(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    text: str,
    theme: dict[str, Any] = THEME_WHITE,
    fill_rgb: RGBColor | None = None,
    border_rgb: RGBColor | None = None,
    text_rgb: RGBColor | None = None,
    font_size_pt: float = 12.5,
    bold: bool = False,
    border_pt: float = 1.0,
    align=PP_ALIGN.CENTER,
):
    """Flat, crisp, shadow-free native rectangle node for clinical flowcharts / timelines."""
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill_rgb is None:
        if theme["node_fill"] is not None:
            shape.fill.solid()
            shape.fill.fore_color.rgb = theme["node_fill"]
        else:
            shape.fill.background()
    else:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_rgb

    b_col = border_rgb if border_rgb is not None else theme["node_border"]
    shape.line.color.rgb = b_col
    shape.line.width = Pt(border_pt)
    strip_office_shadows(shape)

    tf = shape.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.08)
    tf.margin_right = Inches(0.08)
    tf.margin_top = Inches(0.05)
    tf.margin_bottom = Inches(0.05)

    lines = text.split("\n")
    t_col = text_rgb if text_rgb is not None else theme["text"]
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        fill_para(
            p,
            line,
            size_pt=font_size_pt,
            color_rgb=t_col,
            bold=bold,
            bold_color_rgb=theme.get("bold_text", theme["title"]),
            alert_color_rgb=theme["alert"],
            align=align,
            line_spacing=1.16,
            space_after_pt=2.0 if idx < len(lines) - 1 else 0.0,
        )
    return shape


def set_notes(slide, text: str) -> None:
    notes_slide = slide.notes_slide
    tf = notes_slide.notes_text_frame
    tf.clear()
    lines = text.strip().splitlines()
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.text = line


def safe_save_pptx(
    prs: Presentation,
    target_path: str | Path,
    write_manifest: str | Path | None = None,
) -> Path:
    """Save PPTX safely; if file is locked/open in PowerPoint, save with timestamp suffix.

    Always prints ``[SAVED] <actual_path>`` and returns the actual written Path so downstream
    audit scripts never inspect a stale locked file.
    """
    target = Path(target_path)
    target.parent.mkdir(parents=True, exist_ok=True)
    try:
        prs.save(str(target))
        saved = target.resolve()
        print(f"[SAVED] {saved}")
    except PermissionError:
        stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        fallback = target.with_name(f"{target.stem}_updated_{stamp}{target.suffix}")
        prs.save(str(fallback))
        saved = fallback.resolve()
        print(f"[WARN] Target file is locked/open in PowerPoint; saved safely to: {saved}")
        print(f"[SAVED] {saved}")

    if write_manifest is not None:
        m_path = Path(write_manifest)
        m_path.parent.mkdir(parents=True, exist_ok=True)
        m_path.write_text(str(saved), encoding="utf-8")
    return saved
