"""Inspect a student-supplied custom PPTX reference deck and extract exact visual tokens.

Prevents design drift or guessed colors ("fix contek desain tanpa salah") while
flagging readability upgrades needed to pass starter-kit quality gates (e.g., if
the reference deck uses tiny <10pt body fonts or low-contrast fills).
"""

from __future__ import annotations

import argparse
import collections
import json
import pathlib
import sys
from typing import Any

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_FILL
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.oxml.ns import qn

SCRIPTS_DIR = pathlib.Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from pptx_kit import relative_luminance, rgb_to_hex  # noqa: E402
from render_pptx_qa import render_pptx_qa  # noqa: E402


A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


def _hex(c: RGBColor | None) -> str | None:
    if c is None:
        return None
    return f"#{rgb_to_hex(c)}"


def _extract_theme_scheme(prs: Presentation) -> tuple[dict[str, str], dict[str, str]]:
    """Extract XML clrScheme and fontScheme from SlideMaster theme part if present."""
    colors: dict[str, str] = {}
    fonts: dict[str, str] = {}
    try:
        master = prs.slide_masters[0]
        for rel in master.part.rels.values():
            if "theme" in rel.reltype:
                root = etree.fromstring(rel.target_part.blob)
                clr = root.find(f".//{{{A_NS}}}clrScheme")
                if clr is not None:
                    for child in clr:
                        tag = etree.QName(child.tag).localname
                        srgb = child.find(f"{{{A_NS}}}srgbClr")
                        sysclr = child.find(f"{{{A_NS}}}sysClr")
                        val = None
                        if srgb is not None:
                            val = srgb.get("val")
                        elif sysclr is not None:
                            val = sysclr.get("lastClr") or sysclr.get("val")
                        if val and len(val) == 6:
                            colors[tag] = f"#{val.upper()}"
                fnt = root.find(f".//{{{A_NS}}}fontScheme")
                if fnt is not None:
                    maj = fnt.find(f"{{{A_NS}}}majorFont/{{{A_NS}}}latin")
                    min_f = fnt.find(f"{{{A_NS}}}minorFont/{{{A_NS}}}latin")
                    if maj is not None and maj.get("typeface"):
                        fonts["major"] = maj.get("typeface")
                    if min_f is not None and min_f.get("typeface"):
                        fonts["minor"] = min_f.get("typeface")
                break
    except Exception:
        pass
    return colors, fonts


def inspect_reference_pptx(pptx_path: pathlib.Path) -> dict[str, Any]:
    prs = Presentation(str(pptx_path))
    w_in = round(prs.slide_width.inches, 3)
    h_in = round(prs.slide_height.inches, 3)

    theme_colors, theme_fonts = _extract_theme_scheme(prs)
    bg_counter: collections.Counter[str] = collections.Counter()
    fill_counter: collections.Counter[str] = collections.Counter()
    title_font_counter: collections.Counter[str] = collections.Counter()
    body_font_counter: collections.Counter[str] = collections.Counter()
    body_sizes: list[float] = []
    rounded_count = 0
    rect_count = 0
    top_bar_hits = 0
    left_strip_hits = 0

    for slide in prs.slides:
        try:
            if slide.background.fill.type == MSO_FILL.SOLID:
                hx = _hex(slide.background.fill.fore_color.rgb)
                if hx:
                    bg_counter[hx] += 1
        except Exception:
            pass

        for shp in slide.shapes:
            sw = shp.width.inches
            sh = shp.height.inches
            sx = shp.left.inches
            sy = shp.top.inches

            auto_type = None
            if shp.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE:
                try:
                    auto_type = shp.auto_shape_type
                except ValueError:
                    auto_type = None

            has_solid_fill = False
            try:
                if shp.fill.type == MSO_FILL.SOLID:
                    has_solid_fill = True
                    hx = _hex(shp.fill.fore_color.rgb)
                    if hx:
                        fill_counter[hx] += 1
            except Exception:
                pass

            if auto_type == MSO_SHAPE.ROUNDED_RECTANGLE:
                rounded_count += 1
            elif auto_type == MSO_SHAPE.RECTANGLE:
                if sx <= 0.05 and sw <= 0.35 and sh >= h_in * 0.45:
                    left_strip_hits += 1
                elif sy <= 0.05 and sh <= 0.35 and sw >= w_in * 0.45:
                    top_bar_hits += 1
                elif has_solid_fill and sw >= 1.2 and sh >= 0.5:
                    rect_count += 1

            if shp.has_text_frame:
                for p in shp.text_frame.paragraphs:
                    for r in p.runs:
                        if not r.text.strip():
                            continue
                        fname = r.font.name
                        fsize = r.font.size.pt if r.font.size else None
                        if fsize is not None:
                            if fsize >= 17.0 and sy <= 1.8:
                                if fname:
                                    title_font_counter[fname] += 1
                            else:
                                body_sizes.append(fsize)
                                if fname:
                                    body_font_counter[fname] += 1
                        elif fname:
                            body_font_counter[fname] += 1

    canvas_hex = bg_counter.most_common(1)[0][0] if bg_counter else theme_colors.get("lt1", "#FFFFFF")

    # Classify palette fills into primary dark color vs vivid accent vs soft surface
    non_canvas = [hx for hx, _ in fill_counter.most_common() if hx != canvas_hex]
    dark_candidates: list[str] = []
    accent_candidates: list[str] = []
    soft_candidates: list[str] = []
    for hx in non_canvas:
        rgb = RGBColor.from_string(hx[1:])
        lum = relative_luminance(rgb)
        if lum < 0.25:
            dark_candidates.append(hx)
        elif lum > 0.78:
            soft_candidates.append(hx)
        else:
            accent_candidates.append(hx)

    primary_hex = (
        dark_candidates[0]
        if dark_candidates
        else theme_colors.get("accent1") or theme_colors.get("dk1") or "#002060"
    )
    secondary_hex = (
        dark_candidates[1]
        if len(dark_candidates) > 1
        else theme_colors.get("accent2") or primary_hex
    )
    accent_hex = (
        accent_candidates[0]
        if accent_candidates
        else theme_colors.get("accent3") or theme_colors.get("accent1") or "#E5CE1A"
    )
    surface_soft_hex = soft_candidates[0] if soft_candidates else "#F8FAFC"

    font_head = (
        title_font_counter.most_common(1)[0][0]
        if title_font_counter
        else theme_fonts.get("major", "Segoe UI")
    )
    font_body = (
        body_font_counter.most_common(1)[0][0]
        if body_font_counter
        else theme_fonts.get("minor", font_head)
    )

    if top_bar_hits > left_strip_hits:
        motif = "top_bar"
    elif left_strip_hits > 0:
        motif = "left_split"
    else:
        motif = "minimal"

    warnings: list[str] = []
    min_obs_body = min(body_sizes) if body_sizes else None
    if min_obs_body is not None and min_obs_body < 10.0:
        warnings.append(
            f"Reference deck has small body text ({min_obs_body:.1f} pt). Starter kit rule upgrades body text to >= 10.0 pt."
        )

    return {
        "mode_name": "custom_adapted",
        "source_file": str(pptx_path.name),
        "slide_count": len(prs.slides),
        "slide_width_in": w_in,
        "slide_height_in": h_in,
        "chrome_motif": motif,
        "rounded_cards": rounded_count > rect_count,
        "font_head": font_head,
        "font_body": font_body,
        "colors": {
            "canvas": canvas_hex,
            "primary": primary_hex,
            "secondary": secondary_hex,
            "accent": accent_hex,
            "surface_soft": surface_soft_hex,
            "row_alt": surface_soft_hex,
        },
        "observed_theme_scheme": theme_colors,
        "observed_top_fills": fill_counter.most_common(10),
        "observed_body_font_pt_range": [round(min(body_sizes), 1), round(max(body_sizes), 1)] if body_sizes else [],
        "adaptation_warnings": warnings,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Inspect a user-supplied custom PPTX template and extract exact visual tokens.")
    parser.add_argument("pptx", type=pathlib.Path, help="Path to user's reference .pptx file")
    parser.add_argument("--out", type=pathlib.Path, default=pathlib.Path("04. Output/design_spec.json"), help="Output design_spec.json path")
    parser.add_argument("--render-dir", type=pathlib.Path, default=None, help="Optional directory to render reference slides as PNGs for visual inspection")
    args = parser.parse_args()

    if not args.pptx.exists():
        print(f"[ERROR] Reference PPTX not found: {args.pptx}")
        sys.exit(1)

    spec = inspect_reference_pptx(args.pptx)
    args.out.parent.mkdir(parents=True, exist_ok=True)
    args.out.write_text(json.dumps(spec, indent=2, ensure_ascii=False), encoding="utf-8")

    print(f"[OK] Extracted custom design tokens -> {args.out}")
    print(f"     - Dimensions : {spec['slide_width_in']} x {spec['slide_height_in']} in ({spec['slide_count']} slides)")
    print(f"     - Motif/Shape: motif={spec['chrome_motif']} | rounded_cards={spec['rounded_cards']}")
    print(f"     - Fonts      : head='{spec['font_head']}' | body='{spec['font_body']}'")
    print(f"     - Palette    : canvas={spec['colors']['canvas']} | primary={spec['colors']['primary']} | accent={spec['colors']['accent']}")
    for w in spec["adaptation_warnings"]:
        print(f"     [UPGRADE] {w}")

    if args.render_dir is not None:
        try:
            render_pptx_qa(args.pptx, args.render_dir, dpi=150)
        except RuntimeError as exc:
            print(f"[WARN] Could not render reference PNGs automatically: {exc}")


if __name__ == "__main__":
    main()
