"""Multi-gate automated quality, readability, contrast, and citation auditor for generated PPTX decks.

Enforces starter-kit strict presentation quality rules:
  1. Citation parity: every inline [n] tag on a slide matches [n] in that slide's 'Sumber:' strip.
  2. Zero markup leaks: catches unrendered **, ^, ~, `, {*}.
  3. Anti-AI & KEP-276/PKN/2025 prose hygiene: zero em-dashes, zero first/second-person pronouns on slide canvas, zero TODO/placeholder strings.
  4. Readability font floor: ensures body/card text >= 10.0 pt and table text >= 8.5 pt (skipping sub/superscripts & footer/source strips).
  5. WCAG contrast safety: flags dark text on dark solid-filled shapes.
  6. Bounds & Speaker Notes audit: flags off-canvas elements and reports missing speaker notes.
"""

from __future__ import annotations

import argparse
import pathlib
import re
import sys

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_FILL
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR
from pptx.oxml.ns import qn

SCRIPTS_DIR = pathlib.Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from pptx_kit import contrast_ratio, relative_luminance  # noqa: E402


PLACEHOLDER_RE = re.compile(
    r"(\[FULL THESIS TITLE\]|\[Advisor Name\]|\[Program Chair|\[Full Student Name\]|\[Not set\]|\bTODO\b|\bTBD\b|\bFIXME\b|CHECKLIST POLISH)",
    re.IGNORECASE,
)
AI_SLOP_RE = re.compile(
    r"\b(revolusioner|holistik|sinergitas|sinergi strategis|di tengah era|tak terbantahkan|"
    r"sebagai penutup yang menarik|transformasi menyeluruh|mengubah lanskap|membuka cakrawala|"
    r"tidak dapat dipungkiri bahwa|delve into|tapestry|game-changer|seamless integration|state-of-the-art)\b",
    re.IGNORECASE,
)
PRONOUN_RE = re.compile(r"\b(saya|aku|kita|kami|anda)\b", re.IGNORECASE)
CITATION_RE = re.compile(r"\[(\d+(?:[–,-]\d+)*)\]")
ASCII_MATH_RE = re.compile(r"(?:\bCO2e?\b|<=|>=|!=)")


def _expand_citation_tokens(text: str) -> set[int]:
    ids: set[int] = set()
    for match in CITATION_RE.finditer(text):
        for part in re.split(r"[,;]", match.group(1)):
            part = part.strip()
            if "–" in part or "-" in part:
                bounds = re.split(r"[–-]", part)
                if len(bounds) == 2 and bounds[0].isdigit() and bounds[1].isdigit():
                    for n in range(int(bounds[0]), int(bounds[1]) + 1):
                        ids.add(n)
            elif part.isdigit():
                ids.add(int(part))
    return ids


def _has_markup_leak(text: str) -> bool:
    if any(tok in text for tok in ("`", "~", "^", "**", "{*}")):
        return True
    cleaned = re.sub(r"\b(?:GEF|SCC|I|tau|τ)\*", "", text)
    return "*" in cleaned


def _get_run_baseline(run) -> int:
    r_pr = run._r.find(qn("a:rPr"))
    if r_pr is not None and r_pr.get("baseline"):
        try:
            return int(r_pr.get("baseline"))
        except ValueError:
            return 0
    return 0


def _get_run_rgb(run) -> RGBColor | None:
    try:
        if run.font.color is not None and run.font.color.type is not None:
            return run.font.color.rgb
    except Exception:
        return None
    return None


def _get_shape_fill_rgb(shp) -> RGBColor | None:
    try:
        if shp.fill.type == MSO_FILL.SOLID:
            return shp.fill.fore_color.rgb
    except Exception:
        return None
    return None


def audit_pptx(
    pptx_path: pathlib.Path,
    min_body_pt: float = 10.0,
    min_table_pt: float = 8.5,
    require_notes: bool = True,
) -> dict[str, list[str]]:
    prs = Presentation(str(pptx_path))
    slide_w = prs.slide_width.inches
    slide_h = prs.slide_h_in if hasattr(prs, "slide_h_in") else prs.slide_height.inches

    errors: list[str] = []
    warnings: list[str] = []
    layout_sigs: list[tuple[int, bool, bool, int]] = []

    for s_idx, slide in enumerate(prs.slides, 1):
        lines_for_citation: list[str] = []
        notes_text = ""
        slide_bg = RGBColor(0xFF, 0xFF, 0xFF)
        try:
            if slide.background.fill.type == MSO_FILL.SOLID and slide.background.fill.fore_color.rgb is not None:
                slide_bg = slide.background.fill.fore_color.rgb
        except Exception:
            pass

        has_table = False
        has_picture = False
        card_count = 0
        solid_rects: list[tuple[float, float, float, float, RGBColor]] = []

        try:
            if slide.notes_slide and slide.notes_slide.notes_text_frame:
                notes_text = slide.notes_slide.notes_text_frame.text.strip()
        except Exception:
            notes_text = ""

        if "—" in notes_text:
            errors.append(f"Slide {s_idx}: em-dash ('—') found in speaker notes.")
        slop_n = AI_SLOP_RE.search(notes_text)
        if slop_n:
            errors.append(f"Slide {s_idx}: AI-slop phrase '{slop_n.group(0)}' found in speaker notes.")
        if s_idx >= 2 and require_notes and not notes_text:
            warnings.append(f"Slide {s_idx}: missing speaker notes.")

        for shp_idx, shp in enumerate(slide.shapes):
            sx = shp.left.inches
            sy = shp.top.inches
            sw = shp.width.inches
            sh = shp.height.inches
            is_footer_or_source = sy >= (slide_h - 1.05)
            is_small_badge = sh <= 0.42 and sw <= 4.5 and not shp.has_table

            if shp.shape_type == MSO_SHAPE_TYPE.PICTURE and sy >= 1.10:
                has_picture = True
                if (
                    s_idx >= 2
                    and not is_footer_or_source
                    and sy >= 1.15
                    and tf_chars >= 80
                    and tf_bold_chars == tf_chars
                ):
                    warnings.append(
                        f"Slide {s_idx} shape[{shp_idx}]: flat all-bold body block ({tf_chars} chars) '{tf_sample[:50]}'. "
                        "Separate bold heading from regular muted description for clear visual hierarchy."
                    )

            if shp.has_table:
                has_table = True

            if sx < -0.05 or sy < -0.05 or (sx + sw) > (slide_w + 0.08) or (sy + sh) > (slide_h + 0.08):
                errors.append(
                    f"Slide {s_idx} shape[{shp_idx}]: out of canvas bounds ({sx:.2f}, {sy:.2f}, w={sw:.2f}, h={sh:.2f})."
                )

            shp_fill = _get_shape_fill_rgb(shp)
            if shp_fill is not None:
                eff_bg = shp_fill
                solid_rects.append((sx, sy, sx + sw, sy + sh, shp_fill))
                if 2.5 <= sw <= 6.5 and sh >= 1.5 and 1.1 <= sy <= 5.5:
                    card_count += 1
            else:
                eff_bg = slide_bg
                cx, cy = sx + sw / 2.0, sy + sh / 2.0
                for rx0, ry0, rx1, ry1, rcol in reversed(solid_rects):
                    if rx0 <= cx <= rx1 and ry0 <= cy <= ry1:
                        eff_bg = rcol
                        break

            if shp.has_text_frame:
                tf_chars = 0
                tf_bold_chars = 0
                tf_sample = ""
                for p in shp.text_frame.paragraphs:
                    full_p = "".join(r.text for r in p.runs)
                    if full_p.strip():
                        lines_for_citation.append(full_p.strip())
                        if not tf_sample:
                            tf_sample = full_p.strip()
                    if "—" in full_p:
                        errors.append(f"Slide {s_idx} shape[{shp_idx}]: em-dash ('—') in '{full_p[:60]}'.")
                    if _has_markup_leak(full_p):
                        errors.append(f"Slide {s_idx} shape[{shp_idx}]: unparsed markup leak in '{full_p[:60]}'.")
                    if not is_footer_or_source and full_p.count("|") >= 2:
                        errors.append(
                            f"Slide {s_idx} shape[{shp_idx}]: fake pipe ('|') table/strip detected in '{full_p[:60]}'. "
                            "Use add_styled_table() or hairline-separated native columns instead."
                        )
                    if not is_footer_or_source:
                        am = ASCII_MATH_RE.search(full_p)
                        if am:
                            warnings.append(
                                f"Slide {s_idx} shape[{shp_idx}]: raw ASCII notation '{am.group(0)}' in '{full_p[:60]}'. "
                                "Use native subscript/superscript (CO~2~e) or Unicode math (≤, ≥, ≠)."
                            )
                    ph = PLACEHOLDER_RE.search(full_p)
                    if ph:
                        errors.append(f"Slide {s_idx} shape[{shp_idx}]: placeholder/TODO '{ph.group(0)}' left in slide.")
                    slop = AI_SLOP_RE.search(full_p)
                    if slop:
                        errors.append(f"Slide {s_idx} shape[{shp_idx}]: AI-slop phrase '{slop.group(0)}' in '{full_p[:60]}'.")
                    if s_idx >= 2:
                        pr = PRONOUN_RE.search(full_p)
                        if pr and "Lampiran" not in full_p:
                            errors.append(f"Slide {s_idx} shape[{shp_idx}]: forbidden pronoun '{pr.group(0)}' on slide text '{full_p[:60]}'.")

                    for r in p.runs:
                        if not r.text.strip():
                            continue
                        rlen = len(r.text.strip())
                        tf_chars += rlen
                        if r.font.bold:
                            tf_bold_chars += rlen
                        if _get_run_baseline(r) != 0:
                            continue
                        pt = r.font.size.pt if r.font.size else None
                        if pt is not None and not is_footer_or_source and not is_small_badge:
                            if pt < min_body_pt:
                                errors.append(
                                    f"Slide {s_idx} shape[{shp_idx}]: body font {pt:.1f}pt < {min_body_pt:.1f}pt floor ('{r.text[:35]}')."
                                )
                        tc = _get_run_rgb(r)
                        if tc is not None:
                            is_large = bool(pt is not None and (pt >= 18.0 or (pt >= 14.0 and r.font.bold)))
                            min_cr = 3.0 if is_large else 4.5
                            cr = contrast_ratio(tc, eff_bg)
                            if cr < min_cr:
                                errors.append(
                                    f"Slide {s_idx} shape[{shp_idx}]: WCAG contrast {cr:.2f}:1 < {min_cr:.1f}:1 "
                                    f"(#{rgb_str(tc)} on #{rgb_str(eff_bg)}): '{r.text.strip()[:30]}'"
                                )

                if (
                    s_idx >= 2
                    and not is_footer_or_source
                    and sy >= 1.15
                    and tf_chars >= 80
                    and tf_bold_chars == tf_chars
                ):
                    warnings.append(
                        f"Slide {s_idx} shape[{shp_idx}]: flat all-bold body block ({tf_chars} chars) '{tf_sample[:50]}'. "
                        "Separate bold heading from regular muted description for clear visual hierarchy."
                    )

            if shp.has_table:
                for r_i, row in enumerate(shp.table.rows):
                    for c_i, cell in enumerate(row.cells):
                        cell_fill = _get_shape_fill_rgb(cell) or slide_bg
                        for p in cell.text_frame.paragraphs:
                            full_c = "".join(r.text for r in p.runs)
                            if full_c.strip():
                                lines_for_citation.append(full_c.strip())
                            if "—" in full_c:
                                errors.append(f"Slide {s_idx} table[{r_i},{c_i}]: em-dash ('—') in '{full_c[:45]}'.")
                            if _has_markup_leak(full_c):
                                errors.append(f"Slide {s_idx} table[{r_i},{c_i}]: markup leak in '{full_c[:45]}'.")
                            slop_t = AI_SLOP_RE.search(full_c)
                            if slop_t:
                                errors.append(f"Slide {s_idx} table[{r_i},{c_i}]: AI-slop phrase '{slop_t.group(0)}'.")
                            pr = PRONOUN_RE.search(full_c)
                            if pr:
                                errors.append(f"Slide {s_idx} table[{r_i},{c_i}]: forbidden pronoun '{pr.group(0)}'.")
                            for r in p.runs:
                                if not r.text.strip() or _get_run_baseline(r) != 0:
                                    continue
                                pt = r.font.size.pt if r.font.size else None
                                if pt is not None and pt < min_table_pt:
                                    errors.append(
                                        f"Slide {s_idx} table[{r_i},{c_i}]: font {pt:.1f}pt < {min_table_pt:.1f}pt floor ('{r.text[:30]}')."
                                    )
                                tc = _get_run_rgb(r)
                                if tc is not None:
                                    cr = contrast_ratio(tc, cell_fill)
                                    if cr < 4.5:
                                        errors.append(
                                            f"Slide {s_idx} table[{r_i},{c_i}]: WCAG contrast {cr:.2f}:1 < 4.5:1 "
                                            f"(#{rgb_str(tc)} on #{rgb_str(cell_fill)})."
                                        )

        if 2 <= s_idx < len(prs.slides):
            layout_sigs.append((s_idx, has_table, has_picture, card_count))

        # Citation parity check for slides with a Sumber: line (skip cover / closing)
        src_lines = [ln for ln in lines_for_citation if ln.startswith("Sumber:")]
        if src_lines:
            body_lines = [ln for ln in lines_for_citation if not ln.startswith("Sumber:")]
            used: set[int] = set()
            for bl in body_lines:
                used |= _expand_citation_tokens(bl)
            defined: set[int] = set()
            for sln in src_lines:
                defined |= _expand_citation_tokens(sln)
            missing = sorted(used - defined)
            unused = sorted(defined - used)
            if missing or unused:
                errors.append(f"Slide {s_idx}: citation mismatch (missing in Sumber={missing}, unused in Sumber={unused}).")

    # Anti-monotony card-grid detector across 3+ consecutive content slides
    for i in range(len(layout_sigs) - 2):
        s_a, tbl_a, pic_a, crd_a = layout_sigs[i]
        s_b, tbl_b, pic_b, crd_b = layout_sigs[i + 1]
        s_c, tbl_c, pic_c, crd_c = layout_sigs[i + 2]
        if (
            not (tbl_a or pic_a or tbl_b or pic_b or tbl_c or pic_c)
            and crd_a >= 3
            and crd_a == crd_b == crd_c
        ):
            warnings.append(
                f"Slides {s_a}–{s_c}: 3 consecutive {crd_a}-card text-only slides detected. "
                "Vary visual rhythm (chart, vector flow diagram, or minimalist table) to prevent AI slide monotony."
            )

    return {"errors": errors, "warnings": warnings, "slide_count": [str(len(prs.slides))]}


def rgb_str(rgb: RGBColor) -> str:
    return f"{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}"


def main() -> None:
    parser = argparse.ArgumentParser(description="Verify editable PPTX compliance with citation, legibility, contrast, and anti-AI rules.")
    parser.add_argument("pptx", type=pathlib.Path, help="Target .pptx file")
    parser.add_argument("--min-body-pt", type=float, default=10.0, help="Minimum readable body font size in pt (default: 10.0)")
    parser.add_argument("--min-table-pt", type=float, default=8.5, help="Minimum readable table font size in pt (default: 8.5)")
    parser.add_argument("--allow-empty-notes", action="store_true", help="Do not warn if slides lack speaker notes")
    args = parser.parse_args()

    if not args.pptx.exists():
        print(f"[ERROR] PPTX file not found: {args.pptx}")
        sys.exit(1)

    res = audit_pptx(
        args.pptx,
        min_body_pt=args.min_body_pt,
        min_table_pt=args.min_table_pt,
        require_notes=not args.allow_empty_notes,
    )
    errs = res["errors"]
    warns = res["warnings"]
    n_slides = res["slide_count"][0]

    for w in warns:
        print(f"[WARN] {w}")

    if errs:
        print(f"[FAIL] {args.pptx.name} ({n_slides} slides): {len(errs)} error(s):")
        for e in errs:
            print(f"       - {e}")
        sys.exit(1)

    print(f"[PASS] {args.pptx.name} ({n_slides} slides):")
    print(f"       - Citation parity [n] vs Sumber: OK | Markup leaks: 0 | Fake '|' tables: 0 | Contrast errors: 0")
    print(f"       - Readability floor (body>={args.min_body_pt}pt, table>={args.min_table_pt}pt): OK | Em-dash/AI placeholders: 0")


if __name__ == "__main__":
    main()
