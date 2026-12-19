"""Reusable native-editable PPTX design system & editorial slide components.

Distills the high-craft academic presentation engine (100% native shapes, flat
zero-shadow styling, XML superscript/subscript rich-text, horizontal-rule tables,
dark-card auto-contrast, readability font-size floors, Pillow illustration trim,
and cohesive 300 DPI Matplotlib chart theming) for both:
  1. Default PKN STAN Editorial Theme (Navy #002060, Cobalt #161794, Gold #E5CE1A)
  2. Custom User Design Adaptation (loaded from inspect_pptx_design.py JSON)
"""

from __future__ import annotations

import json
import pathlib
import re
from dataclasses import dataclass, field
from typing import Iterable

from PIL import Image, ImageChops
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt


MIN_FONT_FLOORS: dict[str, float] = {
    "cover_title": 22.0,
    "slide_title": 18.0,
    "heading": 11.5,
    "body": 10.0,
    "card": 10.0,
    "table": 8.6,
    "caption": 8.8,
    "source": 8.0,
    "footer": 8.0,
    "badge": 8.5,
}


def rgb_from_hex(hex_str: str) -> RGBColor:
    clean = hex_str.strip().lstrip("#").upper()
    if len(clean) != 6:
        raise ValueError(f"Expected 6-digit hex color, got: {hex_str!r}")
    return RGBColor(int(clean[0:2], 16), int(clean[2:4], 16), int(clean[4:6], 16))


def rgb_to_hex(rgb: RGBColor) -> str:
    return f"{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}"


def relative_luminance(rgb: RGBColor | str) -> float:
    """Compute WCAG 2.1 relative luminance in [0.0, 1.0]."""
    c_obj = rgb_from_hex(rgb) if isinstance(rgb, str) else rgb

    def _lin(ch_255: int) -> float:
        c = ch_255 / 255.0
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4

    r, g, b = c_obj[0], c_obj[1], c_obj[2]
    return 0.2126 * _lin(r) + 0.7152 * _lin(g) + 0.0722 * _lin(b)


def contrast_ratio(c1: RGBColor | str, c2: RGBColor | str) -> float:
    """Compute WCAG 2.1 contrast ratio in [1.0, 21.0]."""
    l1 = relative_luminance(c1)
    l2 = relative_luminance(c2)
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


def clamp_font_pt(size_pt: float, role: str = "body") -> float:
    """Enforce strict readability floor so text never shrinks into illegible micro-print."""
    floor = MIN_FONT_FLOORS.get(role, 10.0)
    return max(floor, float(size_pt))


@dataclass
class ThemeTokens:
    mode_name: str = "stan_default"
    slide_w_in: float = 13.333
    slide_h_in: float = 7.5
    chrome_motif: str = "left_split"  # "left_split" | "left_strip" | "top_bar" | "minimal_rule"
    rounded_cards: bool = False

    canvas_hex: str = "#FFFFFF"
    primary_hex: str = "#002060"
    secondary_hex: str = "#161794"
    accent_hex: str = "#E5CE1A"
    accent_dark_hex: str = "#8F7200"
    accent_soft_hex: str = "#FBF5CE"
    positive_hex: str = "#0F766E"
    positive_soft_hex: str = "#E6F7F5"
    warning_hex: str = "#9A4300"
    warning_soft_hex: str = "#FFF4E5"
    surface_soft_hex: str = "#F8FAFC"
    row_alt_hex: str = "#F1F5F9"
    border_hex: str = "#CBD5E1"
    border_light_hex: str = "#E2E8F0"
    ink_hex: str = "#0F172A"
    slate_hex: str = "#334155"
    muted_hex: str = "#59677B"
    white_hex: str = "#FFFFFF"

    font_head: str = "SF Pro Display"
    font_body: str = "SF Pro Text"
    logo_path: str = "templates/assets/logo_pknstan.png"
    footer_tagline: str = "pknstan.ac.id   |   #PKNSTANberKARAKTER"

    canvas: RGBColor = field(init=False)
    primary: RGBColor = field(init=False)
    secondary: RGBColor = field(init=False)
    accent: RGBColor = field(init=False)
    accent_dark: RGBColor = field(init=False)
    accent_soft: RGBColor = field(init=False)
    positive: RGBColor = field(init=False)
    positive_soft: RGBColor = field(init=False)
    warning: RGBColor = field(init=False)
    warning_soft: RGBColor = field(init=False)
    surface_soft: RGBColor = field(init=False)
    row_alt: RGBColor = field(init=False)
    border: RGBColor = field(init=False)
    border_light: RGBColor = field(init=False)
    ink: RGBColor = field(init=False)
    slate: RGBColor = field(init=False)
    muted: RGBColor = field(init=False)
    white: RGBColor = field(init=False)

    def __post_init__(self) -> None:
        self.canvas = rgb_from_hex(self.canvas_hex)
        self.primary = rgb_from_hex(self.primary_hex)
        self.secondary = rgb_from_hex(self.secondary_hex)
        self.accent = rgb_from_hex(self.accent_hex)
        self.accent_dark = rgb_from_hex(self.accent_dark_hex)
        self.accent_soft = rgb_from_hex(self.accent_soft_hex)
        self.positive = rgb_from_hex(self.positive_hex)
        self.positive_soft = rgb_from_hex(self.positive_soft_hex)
        self.warning = rgb_from_hex(self.warning_hex)
        self.warning_soft = rgb_from_hex(self.warning_soft_hex)
        self.surface_soft = rgb_from_hex(self.surface_soft_hex)
        self.row_alt = rgb_from_hex(self.row_alt_hex)
        self.border = rgb_from_hex(self.border_hex)
        self.border_light = rgb_from_hex(self.border_light_hex)
        self.ink = rgb_from_hex(self.ink_hex)
        self.slate = rgb_from_hex(self.slate_hex)
        self.muted = rgb_from_hex(self.muted_hex)
        self.white = rgb_from_hex(self.white_hex)

    @classmethod
    def stan_default(cls) -> "ThemeTokens":
        return cls()

    @classmethod
    def from_dict(cls, spec: dict, pres_cfg: dict | None = None) -> "ThemeTokens":
        colors = spec.get("colors", {})
        pres_cfg = pres_cfg or {}
        base = cls()
        return cls(
            mode_name=spec.get("mode_name", pres_cfg.get("design_mode", "custom")),
            slide_w_in=float(spec.get("slide_width_in", 13.333)),
            slide_h_in=float(spec.get("slide_height_in", 7.5)),
            chrome_motif=spec.get("chrome_motif", "left_strip"),
            rounded_cards=bool(spec.get("rounded_cards", False)),
            canvas_hex=colors.get("canvas", base.canvas_hex),
            primary_hex=colors.get("primary", base.primary_hex),
            secondary_hex=colors.get("secondary", base.secondary_hex),
            accent_hex=colors.get("accent", base.accent_hex),
            accent_dark_hex=colors.get("accent_dark", colors.get("primary", base.accent_dark_hex)),
            accent_soft_hex=colors.get("accent_soft", colors.get("surface_soft", base.accent_soft_hex)),
            positive_hex=colors.get("positive", base.positive_hex),
            positive_soft_hex=colors.get("positive_soft", base.positive_soft_hex),
            warning_hex=colors.get("warning", base.warning_hex),
            warning_soft_hex=colors.get("warning_soft", base.warning_soft_hex),
            surface_soft_hex=colors.get("surface_soft", base.surface_soft_hex),
            row_alt_hex=colors.get("row_alt", base.row_alt_hex),
            border_hex=colors.get("border", base.border_hex),
            border_light_hex=colors.get("border_light", base.border_light_hex),
            ink_hex=colors.get("ink", base.ink_hex),
            slate_hex=colors.get("slate", base.slate_hex),
            muted_hex=colors.get("muted", base.muted_hex),
            font_head=spec.get("font_head", pres_cfg.get("font_head", base.font_head)),
            font_body=spec.get("font_body", pres_cfg.get("font_body", base.font_body)),
            logo_path=pres_cfg.get("campus_logo", base.logo_path),
            footer_tagline=pres_cfg.get("footer_tagline", base.footer_tagline),
        )

    @classmethod
    def from_json(cls, spec_path: pathlib.Path, cfg_path: pathlib.Path | None = None) -> "ThemeTokens":
        spec = json.loads(spec_path.read_text(encoding="utf-8"))
        pres_cfg = {}
        if cfg_path and cfg_path.exists():
            pres_cfg = json.loads(cfg_path.read_text(encoding="utf-8")).get("presentation", {})
        return cls.from_dict(spec, pres_cfg=pres_cfg)


STAN_DEFAULT_THEME = ThemeTokens.stan_default()


def load_theme_from_config(cfg_path: pathlib.Path, design_spec_path: pathlib.Path | None = None) -> ThemeTokens:
    """Resolve active ThemeTokens from magang_config.json and optional custom design_spec.json."""
    cfg = json.loads(cfg_path.read_text(encoding="utf-8")) if cfg_path.exists() else {}
    pres = cfg.get("presentation", {})
    mode = (pres.get("design_mode") or "stan_default").strip().lower()
    if mode != "stan_default" and design_spec_path and design_spec_path.exists():
        return ThemeTokens.from_json(design_spec_path, cfg_path=cfg_path)
    return ThemeTokens(
        mode_name="stan_default",
        font_head=pres.get("font_head", "SF Pro Display"),
        font_body=pres.get("font_body", "SF Pro Text"),
        logo_path=pres.get("campus_logo", "templates/assets/logo_pknstan.png"),
        footer_tagline=pres.get("footer_tagline", "pknstan.ac.id   |   #PKNSTANberKARAKTER"),
    )


def pick_contrast_colors(bg_color: RGBColor, theme: ThemeTokens) -> tuple[RGBColor, RGBColor]:
    """Return WCAG AA (>= 4.5:1) (body_text_color, bold_highlight_color) for any card fill."""
    if relative_luminance(bg_color) < 0.28:
        body_c = theme.white if contrast_ratio(theme.white, bg_color) >= 4.5 else rgb_from_hex("#F8FAFC")
        bold_c = theme.accent if contrast_ratio(theme.accent, bg_color) >= 4.5 else body_c
        return body_c, bold_c
    body_c = theme.slate if contrast_ratio(theme.slate, bg_color) >= 4.5 else theme.ink
    bold_c = theme.primary if contrast_ratio(theme.primary, bg_color) >= 4.5 else body_c
    return body_c, bold_c


# ==========================================================
# LOW-LEVEL XML & RICH-TEXT HELPERS (ZERO SHADOWS!)
# ==========================================================
def clear_effects(shape) -> None:
    """Strip PowerPoint default drop shadows so flat editorial shapes stay crisp."""
    shape.shadow.inherit = False
    sp_pr = shape._element.spPr
    for old in sp_pr.findall(qn("a:effectLst")):
        sp_pr.remove(old)
    sp_pr.append(OxmlElement("a:effectLst"))


def set_slide_bg(slide, color: RGBColor) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def set_run_baseline(run, baseline_val: int) -> None:
    r_pr = run._r.get_or_add_rPr()
    r_pr.set("baseline", str(baseline_val))


def set_shape_border(shape, color: RGBColor, width_pt: float = 0.75) -> None:
    shape.line.color.rgb = color
    shape.line.width = Pt(width_pt)


def clear_border(shape) -> None:
    shape.line.fill.background()


def _emit_rich(
    paragraph,
    text: str,
    size: float = 11.0,
    color: RGBColor = STAN_DEFAULT_THEME.slate,
    font_name: str = STAN_DEFAULT_THEME.font_body,
    bold: bool = False,
    italic: bool = False,
    bold_color: RGBColor | None = None,
    sup_color: RGBColor | None = None,
) -> None:
    token_re = re.compile(r"(\^[^^]+\^|~[^~]+~|\*\*.*?\*\*|\*[^*]+\*)")
    pos = 0
    is_light_text = relative_luminance(color) > 0.75
    resolved_sup = sup_color or (STAN_DEFAULT_THEME.accent if is_light_text else STAN_DEFAULT_THEME.secondary)

    for match in token_re.finditer(text):
        if match.start() > pos:
            r = paragraph.add_run()
            r.text = text[pos:match.start()].replace("\u2605", "*")
            r.font.name = font_name
            r.font.size = Pt(size)
            r.font.color.rgb = color
            r.font.bold = bold
            r.font.italic = italic

        tok = match.group(0)
        if tok.startswith("^") and tok.endswith("^"):
            r = paragraph.add_run()
            r.text = tok[1:-1].replace("\u2605", "*")
            r.font.name = font_name
            r.font.size = Pt(max(7.8, size * 0.72))
            r.font.bold = True
            r.font.color.rgb = resolved_sup
            set_run_baseline(r, 32000)
        elif tok.startswith("~") and tok.endswith("~"):
            r = paragraph.add_run()
            r.text = tok[1:-1].replace("\u2605", "*")
            r.font.name = font_name
            r.font.size = Pt(max(7.8, size * 0.72))
            r.font.bold = bold
            r.font.italic = italic
            r.font.color.rgb = color
            set_run_baseline(r, -24000)
        elif tok.startswith("**") and tok.endswith("**"):
            _emit_rich(
                paragraph,
                tok[2:-2],
                size=size,
                color=bold_color or color,
                font_name=font_name,
                bold=True,
                italic=italic,
                bold_color=bold_color,
                sup_color=sup_color,
            )
        elif tok.startswith("*") and tok.endswith("*"):
            _emit_rich(
                paragraph,
                tok[1:-1],
                size=size,
                color=color,
                font_name=font_name,
                bold=bold,
                italic=True,
                bold_color=bold_color,
                sup_color=sup_color,
            )
        pos = match.end()

    if pos < len(text):
        r = paragraph.add_run()
        r.text = text[pos:].replace("\u2605", "*")
        r.font.name = font_name
        r.font.size = Pt(size)
        r.font.color.rgb = color
        r.font.bold = bold
        r.font.italic = italic


def set_tf_rich(
    tf,
    lines: str | Iterable[str],
    size: float = 11.0,
    color: RGBColor = STAN_DEFAULT_THEME.slate,
    font_name: str = STAN_DEFAULT_THEME.font_body,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    valign: MSO_ANCHOR = MSO_ANCHOR.TOP,
    line_spacing: float = 1.18,
    space_after: float = 5,
    bold: bool = False,
    bold_color: RGBColor | None = None,
    sup_color: RGBColor | None = None,
    role: str = "body",
) -> None:
    tf.clear()
    tf.word_wrap = True
    tf.vertical_anchor = valign
    enforced_size = clamp_font_pt(size, role=role)
    line_list = [lines] if isinstance(lines, str) else list(lines)
    for idx, ln in enumerate(line_list):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        p.space_after = Pt(space_after if idx < len(line_list) - 1 else 0)
        clean = ln.replace("`", "").replace("{*}", "\u2605")
        _emit_rich(
            p,
            clean,
            size=enforced_size,
            color=color,
            font_name=font_name,
            bold=bold,
            bold_color=bold_color,
            sup_color=sup_color,
        )


# ==========================================================
# EDITABLE PRIMITIVE SHAPES & TABLES
# ==========================================================
def create_deck(theme: ThemeTokens = STAN_DEFAULT_THEME) -> Presentation:
    prs = Presentation()
    prs.slide_width = Inches(theme.slide_w_in)
    prs.slide_height = Inches(theme.slide_h_in)
    return prs


def add_rect(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    fill_color: RGBColor | None = STAN_DEFAULT_THEME.white,
    border_color: RGBColor | None = None,
    border_pt: float = 0.75,
    rounded: bool = False,
):
    stype = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(stype, Inches(x), Inches(y), Inches(w), Inches(h))
    if rounded and len(shp.adjustments) > 0:
        shp.adjustments[0] = 0.08
    if fill_color is not None:
        shp.fill.solid()
        shp.fill.fore_color.rgb = fill_color
    else:
        shp.fill.background()
    if border_color is not None:
        set_shape_border(shp, border_color, border_pt)
    else:
        clear_border(shp)
    clear_effects(shp)
    return shp


def add_textbox(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    lines: str | Iterable[str],
    size: float = 11.0,
    color: RGBColor = STAN_DEFAULT_THEME.slate,
    font_name: str = STAN_DEFAULT_THEME.font_body,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    valign: MSO_ANCHOR = MSO_ANCHOR.TOP,
    line_spacing: float = 1.18,
    space_after: float = 5,
    bold: bool = False,
    bold_color: RGBColor | None = None,
    sup_color: RGBColor | None = None,
    margin_lr: float = 0.02,
    margin_tb: float = 0.02,
    role: str = "body",
):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.margin_left = Inches(margin_lr)
    tf.margin_right = Inches(margin_lr)
    tf.margin_top = Inches(margin_tb)
    tf.margin_bottom = Inches(margin_tb)
    set_tf_rich(
        tf,
        lines,
        size=size,
        color=color,
        font_name=font_name,
        align=align,
        valign=valign,
        line_spacing=line_spacing,
        space_after=space_after,
        bold=bold,
        bold_color=bold_color,
        sup_color=sup_color,
        role=role,
    )
    return tb


def add_tint_band(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    fill_color: RGBColor = STAN_DEFAULT_THEME.accent_soft,
    accent_color: RGBColor | None = STAN_DEFAULT_THEME.accent,
    accent_side: str = "left",
    rounded: bool = False,
):
    box = add_rect(slide, x, y, w, h, fill_color=fill_color, border_color=None, rounded=rounded)
    if accent_color is not None:
        if accent_side == "left":
            add_rect(slide, x, y, 0.06, h, fill_color=accent_color)
        elif accent_side == "top":
            add_rect(slide, x, y, w, 0.05, fill_color=accent_color)
    return box


def add_badge(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    text: str,
    fill_color: RGBColor = STAN_DEFAULT_THEME.accent,
    text_color: RGBColor = STAN_DEFAULT_THEME.primary,
    font_size: float = 9.5,
    font_name: str = STAN_DEFAULT_THEME.font_head,
):
    shp = add_rect(slide, x, y, w, h, fill_color=fill_color, border_color=None)
    tf = shp.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.08)
    tf.margin_right = Inches(0.08)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    _emit_rich(
        p,
        text.replace("`", "").replace("{*}", "\u2605"),
        size=clamp_font_pt(font_size, role="badge"),
        color=text_color,
        font_name=font_name,
        bold=True,
    )
    return shp


def add_circle_num(
    slide,
    cx: float,
    cy: float,
    r: float,
    num: int | str,
    fill_color: RGBColor = STAN_DEFAULT_THEME.primary,
    text_color: RGBColor = STAN_DEFAULT_THEME.white,
    border_color: RGBColor | None = None,
    font_size: float = 12.0,
    font_name: str = STAN_DEFAULT_THEME.font_head,
):
    circ = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - r), Inches(cy - r), Inches(2 * r), Inches(2 * r))
    circ.fill.solid()
    circ.fill.fore_color.rgb = fill_color
    if border_color:
        set_shape_border(circ, border_color, 1.5)
    else:
        clear_border(circ)
    clear_effects(circ)
    tf = circ.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    _emit_rich(p, str(num), size=font_size, color=text_color, font_name=font_name, bold=True)
    return circ


def add_arrow_down(slide, cx: float, y: float, h: float = 0.20, color: RGBColor = STAN_DEFAULT_THEME.primary):
    shp = slide.shapes.add_shape(MSO_SHAPE.DOWN_ARROW, Inches(cx - 0.10), Inches(y), Inches(0.20), Inches(h))
    shp.fill.solid()
    shp.fill.fore_color.rgb = color
    clear_border(shp)
    clear_effects(shp)
    return shp


def add_arrow_right(slide, x: float, cy: float, w: float = 0.22, color: RGBColor = STAN_DEFAULT_THEME.primary):
    shp = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x), Inches(cy - 0.09), Inches(w), Inches(0.18))
    shp.fill.solid()
    shp.fill.fore_color.rgb = color
    clear_border(shp)
    clear_effects(shp)
    return shp


def add_dark_card(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    title: str,
    bullets: list[str],
    theme: ThemeTokens = STAN_DEFAULT_THEME,
    fill_color: RGBColor | None = None,
    accent_color: RGBColor | None = None,
    title_size: float = 12.5,
    body_size: float = 10.5,
):
    """Add a dark-filled insight/benchmark card with guaranteed WCAG readable white + accent text."""
    bg = fill_color or theme.primary
    acc = accent_color or theme.accent
    text_c, bold_c = pick_contrast_colors(bg, theme)
    add_rect(slide, x, y, w, h, fill_color=bg, rounded=theme.rounded_cards)
    add_rect(slide, x, y, w, 0.06, fill_color=acc)
    add_textbox(
        slide,
        x + 0.18,
        y + 0.14,
        w - 0.36,
        0.34,
        title,
        size=title_size,
        color=acc if relative_luminance(bg) < 0.28 else theme.primary,
        font_name=theme.font_head,
        bold=True,
        margin_lr=0.0,
        margin_tb=0.0,
        role="heading",
    )
    add_textbox(
        slide,
        x + 0.18,
        y + 0.48,
        w - 0.36,
        h - 0.56,
        bullets,
        size=body_size,
        color=text_c,
        font_name=theme.font_body,
        line_spacing=1.18,
        space_after=5,
        bold_color=bold_c,
        sup_color=bold_c,
        margin_lr=0.0,
        margin_tb=0.0,
        role="card",
    )


def add_kpi_stack(
    slide,
    x: float,
    y: float,
    w: float,
    kpis: list[tuple[str, str, str, RGBColor | str | None]],
    theme: ThemeTokens = STAN_DEFAULT_THEME,
    row_gap: float = 1.48,
) -> None:
    """Render clean hairline-separated KPI blocks without boxy clutter."""
    for idx, (label, val, desc, val_color) in enumerate(kpis):
        ky = y + idx * row_gap
        c_val = rgb_from_hex(val_color) if isinstance(val_color, str) else (val_color or theme.primary)
        if idx > 0:
            add_rect(slide, x, ky - 0.14, w, 0.015, fill_color=theme.border_light)
        add_textbox(slide, x, ky, w, 0.24, label, size=10.5, color=theme.muted, font_name=theme.font_body, bold=True, margin_lr=0.0, role="body")
        add_textbox(slide, x, ky + 0.24, w, 0.48, val, size=24.0, color=c_val, font_name=theme.font_head, bold=True, margin_lr=0.0, role="slide_title")
        add_textbox(slide, x, ky + 0.74, w, 0.68, desc, size=11.5, color=theme.slate, font_name=theme.font_body, line_spacing=1.18, bold_color=theme.primary, sup_color=theme.secondary, margin_lr=0.0, role="body")


def set_cell_border_horizontal(cell, bottom_hex: str | None = "CBD5E1", top_hex: str | None = None, sz: str = "6") -> None:
    """Minimalist editorial table borders (horizontal rules only, zero heavy vertical grid)."""
    tc_pr = cell._tc.get_or_add_tcPr()
    for edge in ("lnL", "lnR", "lnT", "lnB"):
        for old in tc_pr.findall(qn(f"a:{edge}")):
            tc_pr.remove(old)
        ln = OxmlElement(f"a:{edge}")
        hex_val = bottom_hex if edge == "lnB" else (top_hex if edge == "lnT" else None)
        if hex_val:
            ln.set("w", str(int(sz) * 1270))
            solid_fill = OxmlElement("a:solidFill")
            srgb_clr = OxmlElement("a:srgbClr")
            srgb_clr.set("val", hex_val.strip().lstrip("#"))
            solid_fill.append(srgb_clr)
            ln.append(solid_fill)
        else:
            ln.append(OxmlElement("a:noFill"))
        tc_pr.append(ln)


def style_table_cell(
    cell,
    text: str,
    size: float = 9.5,
    color: RGBColor = STAN_DEFAULT_THEME.slate,
    fill_color: RGBColor | None = None,
    bold: bool = False,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    valign: MSO_ANCHOR = MSO_ANCHOR.MIDDLE,
    font_name: str = STAN_DEFAULT_THEME.font_body,
    bold_color: RGBColor | None = None,
    sup_color: RGBColor | None = None,
) -> None:
    if fill_color is not None:
        cell.fill.solid()
        cell.fill.fore_color.rgb = fill_color
    cell.vertical_anchor = valign
    cell.margin_left = Inches(0.09)
    cell.margin_right = Inches(0.09)
    cell.margin_top = Inches(0.04)
    cell.margin_bottom = Inches(0.04)
    set_tf_rich(
        cell.text_frame,
        text,
        size=size,
        color=color,
        font_name=font_name,
        align=align,
        valign=valign,
        line_spacing=1.14,
        space_after=2,
        bold=bold,
        bold_color=bold_color,
        sup_color=sup_color,
        role="table",
    )


def add_styled_table(
    slide,
    x: float,
    y: float,
    col_widths: list[float],
    row_height_header: float,
    row_height_body: float,
    headers: list[str],
    rows: list[list[str]],
    theme: ThemeTokens = STAN_DEFAULT_THEME,
    font_size: float = 9.4,
    center_cols: set[int] | None = None,
    bold_first_col: bool = True,
    highlight_rows: set[int] | None = None,
    highlight_color: RGBColor | str | None = None,
):
    """Build a crisp horizontal-ruled zebra table complying with readability & contrast rules."""
    center_cols = center_cols or set()
    highlight_rows = highlight_rows or set()
    hl_bg = (
        rgb_from_hex(highlight_color)
        if isinstance(highlight_color, str)
        else (highlight_color or theme.surface_soft)
    )
    total_w = sum(col_widths)
    total_h = row_height_header + len(rows) * row_height_body
    shp = slide.shapes.add_table(len(rows) + 1, len(headers), Inches(x), Inches(y), Inches(total_w), Inches(total_h))
    tbl = shp.table
    for ci, w_val in enumerate(col_widths):
        tbl.columns[ci].width = Inches(w_val)

    hdr_hex = rgb_to_hex(theme.primary)
    hdr_text, hdr_bold = pick_contrast_colors(theme.primary, theme)
    for ci, htxt in enumerate(headers):
        c = tbl.cell(0, ci)
        set_cell_border_horizontal(c, hdr_hex, hdr_hex, "8")
        style_table_cell(
            c,
            htxt,
            size=max(9.0, font_size),
            color=hdr_text,
            fill_color=theme.primary,
            bold=True,
            align=PP_ALIGN.CENTER if ci in center_cols else PP_ALIGN.LEFT,
            font_name=theme.font_head,
            bold_color=hdr_bold,
            sup_color=hdr_bold,
        )

    bdr_hex = rgb_to_hex(theme.border)
    for ri, row in enumerate(rows):
        if ri in highlight_rows:
            bg = hl_bg
        else:
            bg = theme.canvas if ri % 2 == 0 else theme.row_alt
        for ci, val in enumerate(row):
            c = tbl.cell(ri + 1, ci)
            set_cell_border_horizontal(c, bdr_hex, None, "4")
            is_bold = (bold_first_col and ci == 0) or (ri in highlight_rows and ci == 0)
            style_table_cell(
                c,
                val,
                size=font_size,
                color=theme.primary if is_bold else theme.slate,
                fill_color=bg,
                bold=is_bold,
                align=PP_ALIGN.CENTER if ci in center_cols else PP_ALIGN.LEFT,
                font_name=theme.font_body,
                bold_color=theme.primary,
                sup_color=theme.secondary,
            )
    return shp


# ==========================================================
# EDITORIAL SLIDE TEMPLATES (CHROME, COVER, CLOSING)
# ==========================================================
def add_chrome(
    slide,
    theme: ThemeTokens,
    section_label: str,
    title: str,
    takeaway: str,
    sources: list[str],
    page_label: str,
    deck_label: str = "",
    speaker_notes: str = "",
) -> None:
    set_slide_bg(slide, theme.canvas)

    if theme.chrome_motif == "left_split":
        add_rect(slide, 0.0, 0.0, 0.08, 5.5, fill_color=theme.primary)
        add_rect(slide, 0.0, 5.5, 0.08, 2.0, fill_color=theme.accent)
    elif theme.chrome_motif == "left_strip":
        add_rect(slide, 0.0, 0.0, 0.10, theme.slide_h_in, fill_color=theme.primary)
    elif theme.chrome_motif == "top_bar":
        add_rect(slide, 0.0, 0.0, theme.slide_w_in, 0.09, fill_color=theme.primary)
        add_rect(slide, 0.0, 0.09, theme.slide_w_in, 0.03, fill_color=theme.accent)

    logo_file = pathlib.Path(theme.logo_path)
    if not logo_file.exists():
        alt_logo = pathlib.Path(__file__).resolve().parent.parent / theme.logo_path
        if alt_logo.exists():
            logo_file = alt_logo
    title_x = 0.45
    if logo_file.exists():
        slide.shapes.add_picture(str(logo_file), Inches(0.45), Inches(0.22), width=Inches(0.48), height=Inches(0.48))
        add_rect(slide, 1.03, 0.24, 0.03, 0.44, fill_color=theme.accent)
        title_x = 1.16

    add_textbox(
        slide,
        title_x,
        0.18,
        theme.slide_w_in - title_x - 0.5,
        0.24,
        section_label,
        size=10.0,
        color=theme.secondary,
        font_name=theme.font_body,
        bold=True,
        margin_lr=0.0,
        margin_tb=0.0,
        role="body",
    )
    add_textbox(
        slide,
        title_x,
        0.40,
        theme.slide_w_in - title_x - 0.45,
        0.42,
        title,
        size=20.0,
        color=theme.primary,
        font_name=theme.font_head,
        bold=True,
        margin_lr=0.0,
        margin_tb=0.0,
        role="slide_title",
    )
    if takeaway:
        add_textbox(
            slide,
            0.45,
            0.85,
            theme.slide_w_in - 0.93,
            0.30,
            takeaway,
            size=11.5,
            color=theme.slate,
            font_name=theme.font_body,
            margin_lr=0.0,
            margin_tb=0.0,
            role="body",
        )
    add_rect(slide, 0.45, 1.18, theme.slide_w_in - 0.90, 0.015, fill_color=theme.border_light)

    if sources:
        src_str = "**Sumber:** " + "  ".join(re.sub(r"^(\[\d+(?:[–-]\d+)?\])", r"**\1**", s.strip()) for s in sources)
        add_textbox(
            slide,
            0.45,
            6.62,
            theme.slide_w_in - 0.90,
            0.44,
            src_str,
            size=8.2,
            color=theme.muted,
            font_name=theme.font_body,
            valign=MSO_ANCHOR.BOTTOM,
            line_spacing=1.12,
            bold_color=theme.primary,
            margin_lr=0.0,
            margin_tb=0.0,
            role="source",
        )

    add_rect(slide, 0.45, 7.12, theme.slide_w_in - 0.90, 0.012, fill_color=theme.border)
    footer_left = f"{theme.footer_tagline}   ·   {deck_label}" if deck_label else theme.footer_tagline
    add_textbox(slide, 0.45, 7.16, 9.2, 0.24, footer_left, size=8.2, color=theme.muted, font_name=theme.font_body, margin_lr=0.0, margin_tb=0.0, role="footer")
    add_textbox(slide, theme.slide_w_in - 2.33, 7.16, 1.88, 0.24, page_label, size=9.0, color=theme.primary, font_name=theme.font_head, bold=True, align=PP_ALIGN.RIGHT, margin_lr=0.0, margin_tb=0.0, role="footer")

    if speaker_notes:
        ntf = slide.notes_slide.notes_text_frame
        if ntf is not None:
            ntf.text = speaker_notes


def add_cover_slide(
    prs: Presentation,
    theme: ThemeTokens,
    badge_text: str,
    institution_title: str,
    program_subtitle: str,
    deck_title_lines: list[str],
    metadata_lines: list[str],
    page_label: str = "Slide 1",
    hero_img_path: str | pathlib.Path | None = None,
    hero_caption_lines: list[str] | None = None,
    speaker_notes: str = "",
):
    blank = prs.slide_layouts[6]
    slide = prs.slides.add_slide(blank)
    set_slide_bg(slide, theme.canvas)

    if theme.chrome_motif == "top_bar":
        add_rect(slide, 0.0, 0.0, theme.slide_w_in, 0.16, fill_color=theme.primary)
        add_rect(slide, 0.0, 0.16, theme.slide_w_in, 0.05, fill_color=theme.accent)
    else:
        add_rect(slide, 0.0, 0.0, 0.14, 5.2, fill_color=theme.primary)
        add_rect(slide, 0.0, 5.2, 0.14, 2.3, fill_color=theme.accent)

    logo_file = pathlib.Path(theme.logo_path)
    if not logo_file.exists():
        alt_logo = pathlib.Path(__file__).resolve().parent.parent / theme.logo_path
        if alt_logo.exists():
            logo_file = alt_logo
    hdr_x = 0.55
    if logo_file.exists():
        slide.shapes.add_picture(str(logo_file), Inches(0.55), Inches(0.45), width=Inches(0.72), height=Inches(0.72))
        add_rect(slide, 1.40, 0.48, 0.035, 0.66, fill_color=theme.accent)
        hdr_x = 1.56

    add_textbox(
        slide,
        hdr_x,
        0.48,
        6.8,
        0.66,
        [f"**{institution_title}**", program_subtitle],
        size=11.0,
        color=theme.slate,
        font_name=theme.font_body,
        bold_color=theme.primary,
        space_after=2,
        margin_lr=0.0,
        role="body",
    )

    has_right_panel = hero_img_path is not None and pathlib.Path(hero_img_path).exists()
    content_w = 7.45 if has_right_panel else 11.9

    badge_text_c = theme.primary if relative_luminance(theme.accent) > 0.45 else theme.white
    add_badge(slide, 0.55, 1.50, 4.10, 0.36, badge_text, fill_color=theme.accent, text_color=badge_text_c, font_size=10.0, font_name=theme.font_head)
    add_textbox(
        slide,
        0.55,
        2.02,
        content_w,
        2.45,
        deck_title_lines,
        size=25.0,
        color=theme.primary,
        font_name=theme.font_head,
        bold=True,
        line_spacing=1.18,
        space_after=4,
        margin_lr=0.0,
        role="cover_title",
    )
    add_rect(slide, 0.55, 4.58, 1.6, 0.06, fill_color=theme.accent)
    add_rect(slide, 0.55, 4.92, 0.05, 1.55, fill_color=theme.primary)
    add_textbox(
        slide,
        0.78,
        4.90,
        content_w - 0.25,
        1.65,
        metadata_lines,
        size=11.5,
        color=theme.slate,
        font_name=theme.font_body,
        bold_color=theme.primary,
        line_spacing=1.28,
        space_after=6,
        margin_lr=0.0,
        role="body",
    )

    if has_right_panel:
        add_picture_fit(slide, hero_img_path, 8.18, 1.15, 4.70, 4.45)
        if hero_caption_lines:
            add_textbox(
                slide,
                8.15,
                5.72,
                4.75,
                0.75,
                hero_caption_lines,
                size=10.5,
                color=theme.slate,
                font_name=theme.font_body,
                bold_color=theme.primary,
                align=PP_ALIGN.CENTER,
                space_after=2,
                role="body",
            )

    add_rect(slide, 0.55, 7.12, theme.slide_w_in - 1.00, 0.012, fill_color=theme.border)
    add_textbox(slide, 0.55, 7.16, 9.0, 0.24, theme.footer_tagline, size=8.4, color=theme.muted, font_name=theme.font_body, margin_lr=0.0, margin_tb=0.0, role="footer")
    add_textbox(slide, theme.slide_w_in - 2.33, 7.16, 1.88, 0.24, page_label, size=9.0, color=theme.primary, font_name=theme.font_head, bold=True, align=PP_ALIGN.RIGHT, margin_lr=0.0, margin_tb=0.0, role="footer")

    if speaker_notes:
        slide.notes_slide.notes_text_frame.text = speaker_notes
    return slide


def add_closing_slide(
    prs: Presentation,
    theme: ThemeTokens,
    badge_text: str,
    heading_lines: list[str],
    summary_items: list[tuple[str, str]],
    contact_lines: list[str],
    page_label: str,
    closing_img_path: str | pathlib.Path | None = None,
    speaker_notes: str = "",
):
    blank = prs.slide_layouts[6]
    slide = prs.slides.add_slide(blank)
    set_slide_bg(slide, theme.canvas)

    add_rect(slide, 0.0, 0.0, 0.14, 5.2, fill_color=theme.primary)
    add_rect(slide, 0.0, 5.2, 0.14, 2.3, fill_color=theme.accent)

    has_img = closing_img_path is not None and pathlib.Path(closing_img_path).exists()
    left_w = 7.4 if has_img else 11.9

    badge_text_c = theme.primary if relative_luminance(theme.accent) > 0.45 else theme.white
    add_badge(slide, 0.55, 0.58, 3.3, 0.34, badge_text, fill_color=theme.accent, text_color=badge_text_c, font_size=9.5, font_name=theme.font_head)
    add_textbox(slide, 0.55, 1.06, left_w, 1.12, heading_lines, size=24.0, color=theme.primary, font_name=theme.font_head, bold=True, line_spacing=1.18, margin_lr=0.0, role="cover_title")
    add_rect(slide, 0.55, 2.34, 1.4, 0.05, fill_color=theme.accent)

    for idx, (stitle, sbody) in enumerate(summary_items[:3]):
        sy = 2.58 + idx * 0.98
        add_tint_band(slide, 0.55, sy, left_w, 0.84, fill_color=theme.surface_soft, accent_color=theme.primary, accent_side="left")
        add_textbox(slide, 0.78, sy + 0.08, left_w - 0.35, 0.28, stitle, size=12.5, color=theme.primary, font_name=theme.font_head, bold=True, margin_lr=0.0, role="heading")
        add_textbox(slide, 0.78, sy + 0.36, left_w - 0.35, 0.44, sbody, size=11.5, color=theme.slate, font_name=theme.font_body, margin_lr=0.0, role="body")

    add_textbox(slide, 0.55, 5.75, left_w, 0.85, contact_lines, size=11.0, color=theme.slate, bold_color=theme.primary, font_name=theme.font_body, line_spacing=1.22, margin_lr=0.0, role="body")

    if has_img:
        add_picture_fit(slide, closing_img_path, 8.20, 1.10, 4.68, 5.35)

    add_rect(slide, 0.55, 7.12, theme.slide_w_in - 1.00, 0.012, fill_color=theme.border)
    add_textbox(slide, 0.55, 7.16, 9.0, 0.24, theme.footer_tagline, size=8.4, color=theme.muted, font_name=theme.font_body, margin_lr=0.0, margin_tb=0.0, role="footer")
    add_textbox(slide, theme.slide_w_in - 2.33, 7.16, 1.88, 0.24, page_label, size=9.0, color=theme.primary, font_name=theme.font_head, bold=True, align=PP_ALIGN.RIGHT, margin_lr=0.0, margin_tb=0.0, role="footer")

    if speaker_notes:
        slide.notes_slide.notes_text_frame.text = speaker_notes
    return slide


# ==========================================================
# IMAGE CROPPING, MATPLOTLIB COHESION, SLIDE UTILS
# ==========================================================
def trim_white_border(src_path: str | pathlib.Path, dst_path: str | pathlib.Path, pad_px: int = 24) -> tuple[int, int]:
    """Crop excessive pure-white margins around generated editorial artwork."""
    im = Image.open(src_path).convert("RGB")
    bg = Image.new("RGB", im.size, (255, 255, 255))
    diff = ImageChops.difference(im, bg).point(lambda p: 0 if p < 14 else p)
    bbox = diff.getbbox()
    if bbox:
        l, t, r, b = bbox
        l = max(0, l - pad_px)
        t = max(0, t - pad_px)
        r = min(im.width, r + pad_px)
        b = min(im.height, b + pad_px)
        im = im.crop((l, t, r, b))
    out_p = pathlib.Path(dst_path)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    im.save(out_p, quality=95)
    return im.size


def add_picture_fit(
    slide,
    img_path: str | pathlib.Path,
    box_x: float,
    box_y: float,
    box_w: float,
    box_h: float,
    auto_trim: bool = False,
    trimmed_out_path: str | pathlib.Path | None = None,
    snap_bg_hex: str | None = None,
    snap_tolerance: int = 22,
):
    """Insert image centered inside bounding box preserving exact aspect ratio."""
    target_path = pathlib.Path(img_path)
    if snap_bg_hex:
        import snap_canvas_bg as _scb

        dst = pathlib.Path(trimmed_out_path) if trimmed_out_path else target_path.with_name(f"seamless_{target_path.stem}.png")
        _scb.snap_exterior_background(
            target_path,
            dst,
            target_rgb=_scb.parse_hex_rgb(snap_bg_hex),
            tolerance=snap_tolerance,
            crop_pad=24 if auto_trim else None,
        )
        target_path = dst
        with Image.open(target_path) as im:
            iw, ih = im.size
    elif auto_trim:
        dst = pathlib.Path(trimmed_out_path) if trimmed_out_path else target_path.with_name(f"trimmed_{target_path.stem}.png")
        iw, ih = trim_white_border(target_path, dst)
        target_path = dst
    else:
        with Image.open(target_path) as im:
            iw, ih = im.size

    ratio_img = iw / ih
    ratio_box = box_w / box_h
    if ratio_img > ratio_box:
        w = box_w
        h = box_w / ratio_img
    else:
        h = box_h
        w = box_h * ratio_img
    x = box_x + (box_w - w) / 2.0
    y = box_y + (box_h - h) / 2.0
    return slide.shapes.add_picture(str(target_path), Inches(x), Inches(y), width=Inches(w), height=Inches(h))


def configure_matplotlib_theme(theme: ThemeTokens = STAN_DEFAULT_THEME) -> dict[str, str]:
    """Configure Matplotlib to match active slide theme colors and fonts at 300 DPI."""
    import matplotlib.pyplot as plt

    plt.rcParams["font.sans-serif"] = [theme.font_body, "Segoe UI", "Calibri", "Arial"]
    plt.rcParams["axes.edgecolor"] = theme.border_hex
    plt.rcParams["axes.linewidth"] = 0.8
    plt.rcParams["figure.dpi"] = 300
    plt.rcParams["savefig.dpi"] = 300
    plt.rcParams["axes.spines.top"] = False
    plt.rcParams["axes.spines.right"] = False
    plt.rcParams["text.parse_math"] = False
    return {
        "primary": theme.primary_hex,
        "secondary": theme.secondary_hex,
        "accent": theme.accent_hex,
        "accent_dark": theme.accent_dark_hex,
        "positive": theme.positive_hex,
        "warning": theme.warning_hex,
        "slate": theme.slate_hex,
        "muted": theme.muted_hex,
        "border": theme.border_hex,
        "canvas": theme.canvas_hex,
    }


def reorder_slide(prs: Presentation, old_idx: int, new_idx: int) -> None:
    sld_id_lst = prs.slides._sldIdLst
    el = sld_id_lst[old_idx]
    sld_id_lst.remove(el)
    sld_id_lst.insert(new_idx, el)


def save_presentation_guarded(
    prs: Presentation,
    out_path: str | pathlib.Path,
    workspace_root: str | pathlib.Path | None = None,
    force: bool = False,
    generator: str = "pptx_kit",
) -> pathlib.Path:
    """Save `prs` only if overwrite guard passes, then record its SHA-256 fingerprint."""
    import sys

    scripts_dir = str(pathlib.Path(__file__).resolve().parent)
    if scripts_dir not in sys.path:
        sys.path.insert(0, scripts_dir)
    from output_guard import check_overwrite_allowed, record_output

    target = pathlib.Path(out_path)
    check_overwrite_allowed(target, workspace_root=workspace_root, force=force)
    target.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(target))
    record_output(target, workspace_root=workspace_root, generator=generator)
    return target
