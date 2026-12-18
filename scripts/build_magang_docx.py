#!/usr/bin/env python3
"""Build submission-ready Laporan Magang or optional Proposal Magang (.docx)
strictly conforming to KEP-276/PKN/2025 (PKN STAN), with:
- Official black-and-white PKN STAN cover logo
- Guaranteed 1-page Lembar Pengesahan with TTE breathing room & gray notice
- ALL CAPS Pernyataan Keaslian with left-offset Materai & right TTE block
- Native Word multilevel numbering (word/numbering.xml) for headings (1.1, 3.1.1) and lists (1), a., bullets)
- Live Zotero Word fields (ADDIN ZOTERO_ITEM CSL_CITATION + ADDIN ZOTERO_BIBL + ZOTERO_PREF_1)
- Clean Word core metadata locked to the student's name
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import random
import re
import string
import sys
import tempfile
import zipfile
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor
from lxml import etree

FONT_NAME = "Times New Roman"
BLACK = RGBColor(0, 0, 0)
TTE_GRAY = RGBColor(153, 153, 153)
PRINT_WIDTH_DXA = 7938  # A4 (11906 dxa) - Left 4cm (2268) - Right 3cm (1701)
CHAPTER_ROMAN = {1: "I", 2: "II", 3: "III", 4: "IV", 5: "V"}
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _set_run_font(
    run,
    size_pt: float = 12,
    bold: bool | None = False,
    italic: bool = False,
    color: RGBColor = BLACK,
) -> None:
    run.font.name = FONT_NAME
    run.font.size = Pt(size_pt)
    if bold is not None:
        run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
        rFonts.set(qn(f"w:{attr}"), FONT_NAME)


def _add_field(paragraph, field_text: str, size_pt: float = 12, bold: bool | None = False) -> None:
    r_begin = paragraph.add_run()
    _set_run_font(r_begin, size_pt=size_pt, bold=bold)
    fld1 = OxmlElement("w:fldChar")
    fld1.set(qn("w:fldCharType"), "begin")
    r_begin._r.append(fld1)

    r_instr = paragraph.add_run()
    _set_run_font(r_instr, size_pt=size_pt, bold=bold)
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {field_text} "
    r_instr._r.append(instr)

    r_sep = paragraph.add_run()
    _set_run_font(r_sep, size_pt=size_pt, bold=bold)
    fld2 = OxmlElement("w:fldChar")
    fld2.set(qn("w:fldCharType"), "separate")
    r_sep._r.append(fld2)

    r_val = paragraph.add_run("1")
    _set_run_font(r_val, size_pt=size_pt, bold=bold)

    r_end = paragraph.add_run()
    _set_run_font(r_end, size_pt=size_pt, bold=bold)
    fld3 = OxmlElement("w:fldChar")
    fld3.set(qn("w:fldCharType"), "end")
    r_end._r.append(fld3)


def _add_formatted_runs(paragraph, text: str, size_pt: float = 12, base_bold: bool = False) -> None:
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*|_[^_]+_)")
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            _set_run_font(paragraph.add_run(text[pos : m.start()]), size_pt=size_pt, bold=base_bold)
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            _set_run_font(paragraph.add_run(tok[2:-2]), size_pt=size_pt, bold=True)
        else:
            _set_run_font(paragraph.add_run(tok[1:-1]), size_pt=size_pt, bold=base_bold, italic=True)
        pos = m.end()
    if pos < len(text):
        _set_run_font(paragraph.add_run(text[pos:]), size_pt=size_pt, bold=base_bold)


def _gen_cit_id() -> str:
    return "".join(random.choices(string.ascii_letters + string.digits, k=8))


def _synthesize_zotero_from_refs(refs: list[dict[str, Any]], texts: list[str]) -> tuple[dict[str, Any], list[Any]]:
    items: dict[str, Any] = {}
    specs: list[Any] = []
    seen_patterns: set[str] = set()
    full_blob = "\n".join(texts)

    for idx, ref in enumerate(refs, start=1):
        key = ref.get("zotero_key") or f"MAGANG{idx:03d}"
        authors_str = str(ref.get("authors", "Anonim")).strip()
        year = str(ref.get("year", "n.d.")).strip()
        title = str(ref.get("title", "")).strip()
        source = str(ref.get("source", "")).strip()
        csl_type = (
            "legislation"
            if ref.get("type") == "regulation"
            else ("article-journal" if ref.get("type") in ("article", "journal") else "book")
        )

        items[key] = {
            "id": key,
            "type": csl_type,
            "title": title,
            "publisher": source,
            "author": [{"literal": authors_str}],
            "issued": {"date-parts": [[year[:4]]]} if year[:4].isdigit() else {"literal": year},
        }
        if ref.get("url"):
            items[key]["URL"] = ref["url"]

        first_author = re.split(r"[,&]", authors_str)[0].strip()
        candidates = [authors_str, first_author]
        if first_author and " " in first_author and "," not in authors_str[: len(first_author) + 2]:
            candidates.append(first_author.split()[0])
        if "&" in authors_str:
            parts = [p.strip().split(",")[0].strip() for p in authors_str.split("&")]
            if len(parts) == 2:
                candidates.append(f"{parts[0]} & {parts[1]}")
                candidates.append(f"{parts[0]} dan {parts[1]}")

        for cand in candidates:
            if not cand:
                continue
            p1 = f"({cand}, {year})"
            if p1 in full_blob and p1 not in seen_patterns:
                seen_patterns.add(p1)
                specs.append([p1, [[key, "", "", False]]])
            p2 = f"{cand} ({year})"
            if p2 in full_blob and p2 not in seen_patterns:
                seen_patterns.add(p2)
                specs.append([p2, [[key, "", "", True]], f"{cand} ", f"({year})"])

    zmap = {
        "user_uri_prefix": "http://zotero.org/users/0/items/",
        "csl_schema": "https://github.com/citation-style-language/schema/raw/master/csl-citation.json",
        "items": items,
    }
    return zmap, specs


class CitationEngine:
    def __init__(self, zmap: dict[str, Any] | None, specs_list: list[Any] | None, provider: str = "zotero"):
        self.zmap = zmap or {}
        self.provider = (provider or "zotero").strip().lower()
        self.specs = {sp[0]: sp for sp in (specs_list or [])}
        self.emitted_keys: list[str] = []
        if self.specs:
            pat = "|".join(re.escape(k) for k in sorted(self.specs, key=lambda x: -len(x)))
            self.regex = re.compile(pat)
        else:
            self.regex = None

    def _build_csl_payload(self, display_text: str, item_tuples: list[Any]) -> dict[str, Any]:
        citation_items = []
        prefix = self.zmap.get("user_uri_prefix", "http://zotero.org/users/0/items/")
        items = self.zmap.get("items", {})
        for idx, tup in enumerate(item_tuples, 1):
            key, locator, label, suppress_author = tup
            entry: dict[str, Any] = {
                "id": idx,
                "uris": [f"{prefix}{key}"],
                "itemData": items.get(key, {"id": key, "title": key}),
            }
            if locator:
                entry["locator"] = locator
                entry["label"] = label or "page"
            if suppress_author:
                entry["suppress-author"] = True
            citation_items.append(entry)
            if key not in self.emitted_keys:
                self.emitted_keys.append(key)
        return {
            "citationID": _gen_cit_id(),
            "properties": {"formattedCitation": display_text, "plainCitation": display_text, "noteIndex": 0},
            "citationItems": citation_items,
            "schema": self.zmap.get(
                "csl_schema",
                "https://github.com/citation-style-language/schema/raw/master/csl-citation.json",
            ),
        }

    def append_rich_line(self, paragraph, text: str, size_pt: float = 12, base_bold: bool = False) -> None:
        if self.regex is None:
            _add_formatted_runs(paragraph, text, size_pt=size_pt, base_bold=base_bold)
            return
        pos = 0
        for m in self.regex.finditer(text):
            if m.start() > pos:
                _add_formatted_runs(paragraph, text[pos : m.start()], size_pt=size_pt, base_bold=base_bold)
            matched = m.group(0)
            spec = self.specs[matched]
            if len(spec) == 2:
                _, item_tuples = spec
                prefix, field_display = "", matched
            else:
                _, item_tuples, prefix, field_display = spec
            if prefix:
                _set_run_font(paragraph.add_run(prefix), size_pt=size_pt, bold=base_bold)
            if self.provider in ("mendeley", "apa_static", "static"):
                for tup in item_tuples:
                    if tup[0] not in self.emitted_keys:
                        self.emitted_keys.append(tup[0])
                _set_run_font(paragraph.add_run(field_display), size_pt=size_pt, bold=base_bold)
            else:
                payload = self._build_csl_payload(field_display, item_tuples)
                r_b = paragraph.add_run()
                _set_run_font(r_b, size_pt=size_pt, bold=base_bold)
                fc_b = OxmlElement("w:fldChar")
                fc_b.set(qn("w:fldCharType"), "begin")
                r_b._r.append(fc_b)

                r_i = paragraph.add_run()
                _set_run_font(r_i, size_pt=size_pt, bold=base_bold)
                ins = OxmlElement("w:instrText")
                ins.set(qn("xml:space"), "preserve")
                ins.text = f" ADDIN ZOTERO_ITEM CSL_CITATION {json.dumps(payload, ensure_ascii=False)} "
                r_i._r.append(ins)

                r_s = paragraph.add_run()
                _set_run_font(r_s, size_pt=size_pt, bold=base_bold)
                fc_s = OxmlElement("w:fldChar")
                fc_s.set(qn("w:fldCharType"), "separate")
                r_s._r.append(fc_s)

                _set_run_font(paragraph.add_run(field_display), size_pt=size_pt, bold=base_bold)

                r_e = paragraph.add_run()
                _set_run_font(r_e, size_pt=size_pt, bold=base_bold)
                fc_e = OxmlElement("w:fldChar")
                fc_e.set(qn("w:fldCharType"), "end")
                r_e._r.append(fc_e)
            pos = m.end()
        if pos < len(text):
            _add_formatted_runs(paragraph, text[pos:], size_pt=size_pt, base_bold=base_bold)


class NumberingRegistry:
    """Tracks dynamic automatic Word numbering definitions to emit into word/numbering.xml."""

    def __init__(self) -> None:
        self.list_blocks: list[tuple[int, str]] = []  # (numId, kind: 'dec'|'alpha'|'dot'|'bullet')
        self.next_list_id = 201

    def new_list(self, kind: str) -> int:
        nid = self.next_list_id
        self.next_list_id += 1
        self.list_blocks.append((nid, kind))
        return nid


def _attach_num_pr(paragraph, num_id: int, ilvl: int = 0) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    for old in pPr.findall(qn("w:numPr")):
        pPr.remove(old)
    numPr = OxmlElement("w:numPr")
    il = OxmlElement("w:ilvl")
    il.set(qn("w:val"), str(ilvl))
    nid = OxmlElement("w:numId")
    nid.set(qn("w:val"), str(num_id))
    numPr.append(il)
    numPr.append(nid)
    pPr.append(numPr)


def _configure_section_margins(section, top_cm: float = 4.0) -> None:
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.left_margin = Cm(4.0)
    section.right_margin = Cm(3.0)
    section.top_margin = Cm(top_cm)
    section.bottom_margin = Cm(3.0)
    section.header_distance = Cm(1.5)
    section.footer_distance = Cm(1.5)


def _set_page_number_format(section, fmt: str = "decimal", start: int | None = None) -> None:
    sectPr = section._sectPr
    for existing in sectPr.findall(qn("w:pgNumType")):
        sectPr.remove(existing)
    pg = OxmlElement("w:pgNumType")
    pg.set(qn("w:fmt"), fmt)
    if start is not None:
        pg.set(qn("w:start"), str(start))
    sectPr.append(pg)


def _clear_header_footer(hf) -> None:
    hf.is_linked_to_previous = False
    for p in list(hf.paragraphs):
        p._element.getparent().remove(p._element)


def _set_top_right_page_number(section) -> None:
    _clear_header_footer(section.header)
    p = section.header.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    _add_field(p, "PAGE", size_pt=12)
    _clear_header_footer(section.footer)


def _set_chapter_header_footer(section) -> None:
    section.different_first_page_header_footer = True
    _clear_header_footer(section.first_page_header)
    _clear_header_footer(section.first_page_footer)
    fp = section.first_page_footer.add_paragraph()
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _add_field(fp, "PAGE", size_pt=12)

    _clear_header_footer(section.header)
    hp = section.header.add_paragraph()
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    _add_field(hp, "PAGE", size_pt=12)
    _clear_header_footer(section.footer)


def _configure_styles(doc: Document) -> None:
    normal = doc.styles["Normal"]
    normal.font.name = FONT_NAME
    normal.font.size = Pt(12)
    normal.font.color.rgb = BLACK
    normal.paragraph_format.line_spacing = 2.0
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    rPr = normal._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
        rFonts.set(qn(f"w:{attr}"), FONT_NAME)

    heading_specs = [
        ("Heading 1", 14, True, WD_ALIGN_PARAGRAPH.CENTER, 0, 12),
        ("Heading 2", 12, True, WD_ALIGN_PARAGRAPH.JUSTIFY, 12, 6),
        ("Heading 3", 12, True, WD_ALIGN_PARAGRAPH.JUSTIFY, 8, 4),
        ("Heading 4", 12, False, WD_ALIGN_PARAGRAPH.JUSTIFY, 6, 4),
        ("Heading 5", 12, False, WD_ALIGN_PARAGRAPH.JUSTIFY, 4, 2),
    ]
    for name, sz, bld, align, sb, sa in heading_specs:
        st = doc.styles[name]
        st.font.name = FONT_NAME
        st.font.size = Pt(sz)
        st.font.bold = bld
        st.font.color.rgb = BLACK
        st.paragraph_format.alignment = align
        st.paragraph_format.line_spacing = 1.5
        st.paragraph_format.space_before = Pt(sb)
        st.paragraph_format.space_after = Pt(sa)
        st.paragraph_format.keep_with_next = True

    def _ensure_builtin_style(style_name: str, style_id: str):
        for existing in doc.styles:
            if existing.style_id == style_id or existing.name.lower() == style_name.lower():
                existing._element.set(qn("w:styleId"), style_id)
                existing._element.attrib.pop(qn("w:customStyle"), None)
                return existing
        st_new = doc.styles.add_style(style_name, 1)
        st_new._element.set(qn("w:styleId"), style_id)
        st_new._element.attrib.pop(qn("w:customStyle"), None)
        return st_new

    def _force_style_font(st) -> None:
        st.font.name = FONT_NAME
        st.font.size = Pt(12)
        st.font.bold = False
        st.font.color.rgb = BLACK
        srPr = st._element.get_or_add_rPr()
        srf = srPr.find(qn("w:rFonts"))
        if srf is None:
            srf = OxmlElement("w:rFonts")
            srPr.insert(0, srf)
        for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
            srf.set(qn(f"w:{attr}"), FONT_NAME)
        for theme_attr in ("asciiTheme", "hAnsiTheme", "cstheme", "eastAsiaTheme"):
            srf.attrib.pop(qn(f"w:{theme_attr}"), None)

    # Staircase TOC geometry: subsub-bab (1.3.1) starts at sub-bab (1.3) title letter (850 dxa = 1.5 cm)
    toc_specs = {
        1: (0, 0, None),
        2: (850, -425, 850),
        3: (1474, -624, 1474),
        4: (2211, -737, 2211),
        5: (2948, -850, 2948),
    }
    for lvl in range(1, 6):
        st = _ensure_builtin_style(f"toc {lvl}", f"TOC{lvl}")
        _force_style_font(st)
        l_dxa, f_dxa, tab_left = toc_specs[lvl]
        pf = st.paragraph_format
        pf.line_spacing = 1.0
        pf.space_before = Pt(6 if lvl == 1 else 0)
        pf.space_after = Pt(0)
        pf.left_indent = Cm(l_dxa / 567.0)
        pf.first_line_indent = Cm(f_dxa / 567.0)
        pPr = st._element.get_or_add_pPr()
        tabs = pPr.find(qn("w:tabs"))
        if tabs is None:
            tabs = OxmlElement("w:tabs")
            pPr.append(tabs)
        for child in list(tabs):
            tabs.remove(child)
        if tab_left is not None:
            ltab = OxmlElement("w:tab")
            ltab.set(qn("w:val"), "left")
            ltab.set(qn("w:pos"), str(tab_left))
            tabs.append(ltab)
        rtab = OxmlElement("w:tab")
        rtab.set(qn("w:val"), "right")
        rtab.set(qn("w:leader"), "dot")
        rtab.set(qn("w:pos"), str(PRINT_WIDTH_DXA))
        tabs.append(rtab)

    # Table of Figures: built-in styleId="TableofFigures", non-bold 12pt, clean 2.1 cm hanging indent
    tof = _ensure_builtin_style("table of figures", "TableofFigures")
    _force_style_font(tof)
    tof.paragraph_format.line_spacing = 1.0
    tof.paragraph_format.space_before = Pt(6)
    tof.paragraph_format.space_after = Pt(0)
    tof.paragraph_format.left_indent = Cm(2.1)
    tof.paragraph_format.first_line_indent = Cm(-2.1)
    tof_pPr = tof._element.get_or_add_pPr()
    tof_tabs = tof_pPr.find(qn("w:tabs"))
    if tof_tabs is None:
        tof_tabs = OxmlElement("w:tabs")
        tof_pPr.append(tof_tabs)
    for child in list(tof_tabs):
        tof_tabs.remove(child)
    ttab_l = OxmlElement("w:tab")
    ttab_l.set(qn("w:val"), "left")
    ttab_l.set(qn("w:pos"), "1191")
    tof_tabs.append(ttab_l)
    ttab = OxmlElement("w:tab")
    ttab.set(qn("w:val"), "right")
    ttab.set(qn("w:leader"), "dot")
    ttab.set(qn("w:pos"), str(PRINT_WIDTH_DXA))
    tof_tabs.append(ttab)

    cap_st = doc.styles["Caption"] if "Caption" in doc.styles else doc.styles.add_style("Caption", 1)
    cap_st.font.name = FONT_NAME
    cap_st.font.size = Pt(12)
    cap_st.font.bold = True
    cap_st.font.italic = False
    cap_st.font.color.rgb = BLACK


def _set_cell_no_borders(cell) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(
        parse_xml(
            f'<w:tcBorders {nsdecls("w")}>'
            '<w:top w:val="none"/><w:left w:val="none"/>'
            '<w:bottom w:val="none"/><w:right w:val="none"/>'
            "</w:tcBorders>"
        )
    )


def _set_cell_thin_borders(cell) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(
        parse_xml(
            f'<w:tcBorders {nsdecls("w")}>'
            '<w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '<w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '<w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            "</w:tcBorders>"
        )
    )


def _add_tte_signature_block(p, prefix_lines: str, is_tte: bool, name: str, nip_line: str, size_pt: float = 11.0, blank_lines: int = 4) -> None:
    """Render signature block matching official PKN STAN TTE spacing & gray notice."""
    _set_run_font(p.add_run(prefix_lines + ("\n" * blank_lines)), size_pt=size_pt)
    if is_tte:
        _set_run_font(p.add_run("Ditandatangani secara elektronik\n"), size_pt=size_pt, color=TTE_GRAY)
    else:
        _set_run_font(p.add_run("\n"), size_pt=size_pt)
    _set_run_font(p.add_run(f"{name}\n{nip_line}"), size_pt=size_pt)


def _add_cover_page(doc: Document, cfg: dict[str, Any], logo_path: Path, mode: str) -> None:
    sec = doc.sections[0]
    _configure_section_margins(sec, top_cm=4.0)
    _set_page_number_format(sec, fmt="lowerRoman", start=1)
    sec.different_first_page_header_footer = True
    _clear_header_footer(sec.first_page_header)
    _clear_header_footer(sec.first_page_footer)
    _clear_header_footer(sec.header)
    _clear_header_footer(sec.footer)

    st = cfg["student"]
    inst = cfg["institution"]
    rep = cfg["report"]
    label = "PROPOSAL MAGANG" if mode == "proposal" else "LAPORAN MAGANG"

    top_lines = [
        inst.get("kementerian", "KEMENTERIAN KEUANGAN REPUBLIK INDONESIA"),
        inst.get("badan", "BADAN PENDIDIKAN DAN PELATIHAN KEUANGAN"),
        inst.get("kampus", "POLITEKNIK KEUANGAN NEGARA STAN"),
        inst.get("kota", "Tangerang Selatan").upper(),
    ]
    p_top = doc.add_paragraph()
    p_top.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_top.paragraph_format.line_spacing = 1.5
    p_top.paragraph_format.space_after = Pt(24)
    _set_run_font(p_top.add_run("\n".join(top_lines)), size_pt=12, bold=True)

    if logo_path.exists():
        p_logo = doc.add_paragraph()
        p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_logo.paragraph_format.space_after = Pt(24)
        p_logo.add_run().add_picture(str(logo_path), width=Cm(4.5))

    p_label = doc.add_paragraph()
    p_label.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_label.paragraph_format.line_spacing = 1.35
    p_label.paragraph_format.space_after = Pt(18)
    _set_run_font(p_label.add_run(f"{label}\nMAHASISWA {st['program_studi'].upper()}"), size_pt=14, bold=True)

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.line_spacing = 1.35
    p_title.paragraph_format.space_after = Pt(36)
    _set_run_font(p_title.add_run(rep["title"].upper()), size_pt=13, bold=True)

    p_by = doc.add_paragraph()
    p_by.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_by.paragraph_format.line_spacing = 1.35
    p_by.paragraph_format.space_after = Pt(36)
    _set_run_font(p_by.add_run(f"Diajukan oleh:\n{st['name']}\nNPM {st['npm']}"), size_pt=12)

    p_bot = doc.add_paragraph()
    p_bot.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_bot.paragraph_format.line_spacing = 1.5
    _set_run_font(
        p_bot.add_run(
            f"Untuk Memenuhi Sebagian dari Syarat-syarat\n"
            f"Dinyatakan Lulus Program Studi {st['program_studi']}\n"
            f"Tahun {inst.get('tahun', '2027')}"
        ),
        size_pt=12,
    )


def _add_approval_page(doc: Document, cfg: dict[str, Any], mode: str) -> None:
    sec = doc.add_section(WD_SECTION.NEW_PAGE)
    _configure_section_margins(sec, top_cm=4.0)
    sec.different_first_page_header_footer = False
    _set_page_number_format(sec, fmt="lowerRoman", start=2)
    _set_top_right_page_number(sec)

    st = cfg["student"]
    sup = cfg["supervisors"]
    inst = cfg["institution"]
    mitra = cfg["mitra_magang"]
    rep = cfg["report"]
    label = "PROPOSAL MAGANG" if mode == "proposal" else "LAPORAN MAGANG"

    p_top = doc.add_paragraph()
    p_top.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_top.paragraph_format.line_spacing = 1.1
    p_top.paragraph_format.space_after = Pt(6)
    _set_run_font(
        p_top.add_run(
            f"{inst.get('kementerian', 'KEMENTERIAN KEUANGAN REPUBLIK INDONESIA')}\n"
            f"{inst.get('badan', 'BADAN PENDIDIKAN DAN PELATIHAN KEUANGAN')}\n"
            f"{inst.get('kampus', 'POLITEKNIK KEUANGAN NEGARA STAN')}\n"
            f"{inst.get('kota', 'Tangerang Selatan').upper()}"
        ),
        size_pt=11,
        bold=True,
    )

    p_h = doc.add_paragraph()
    p_h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_h.paragraph_format.line_spacing = 1.1
    p_h.paragraph_format.space_after = Pt(6)
    _set_run_font(p_h.add_run(f"LEMBAR PENGESAHAN\n{label}"), size_pt=11.5, bold=True)

    tbl = doc.add_table(rows=0, cols=3)
    tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
    rows_data = [
        ("NAMA", ":", st["name"].upper()),
        ("NOMOR POKOK MAHASISWA", ":", st["npm"].upper()),
        ("PROGRAM STUDI", ":", st["program_studi"].upper()),
        ("KONSENTRASI", ":", st.get("konsentrasi", "-").upper()),
        ("MITRA MAGANG", ":", f"{mitra['nama_instansi']} ({mitra['unit_divisi']})".upper()),
        (f"JUDUL {label}", ":", rep["title"].upper()),
    ]
    widths = [Cm(5.2), Cm(0.4), Cm(8.4)]
    for k, sep, v in rows_data:
        row = tbl.add_row().cells
        for idx, val in enumerate((k, sep, v)):
            row[idx].width = widths[idx]
            _set_cell_no_borders(row[idx])
            p = row[idx].paragraphs[0]
            p.paragraph_format.line_spacing = 1.08
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(1)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            _set_run_font(p.add_run(val), size_pt=10.5)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)

    sig_tbl = doc.add_table(rows=1, cols=2)
    sig_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = sig_tbl.rows[0].cells
    c_left.width = Cm(7.0)
    c_right.width = Cm(7.0)
    _set_cell_no_borders(c_left)
    _set_cell_no_borders(c_right)

    p_l = c_left.paragraphs[0]
    p_l.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_l.paragraph_format.line_spacing = 1.08
    _add_tte_signature_block(
        p_l,
        "Menyetujui\nPembimbing Lapangan,",
        bool(sup.get("pl_tte", False)),
        sup["pl_name"],
        f"NIP {sup['pl_nip']}",
        size_pt=10.5,
        blank_lines=4,
    )

    p_r = c_right.paragraphs[0]
    p_r.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_r.paragraph_format.line_spacing = 1.08
    _add_tte_signature_block(
        p_r,
        "\nDosen Pembimbing Magang,",
        bool(sup.get("dpm_tte", True)),
        sup["dpm_name"],
        f"NIP {sup['dpm_nip']}",
        size_pt=10.5,
        blank_lines=4,
    )

    # Kaprodi centered-offset (per Rendy layout) so it sits crisply on page i
    kap_tbl = doc.add_table(rows=1, cols=2)
    kap_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    kc0, kc1 = kap_tbl.rows[0].cells
    kc0.width = Cm(4.2)
    kc1.width = Cm(9.8)
    _set_cell_no_borders(kc0)
    _set_cell_no_borders(kc1)

    p_k = kc1.paragraphs[0]
    p_k.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_k.paragraph_format.line_spacing = 1.08
    p_k.paragraph_format.space_before = Pt(6)
    _add_tte_signature_block(
        p_k,
        f"{inst.get('kota', 'Tangerang Selatan')}, {sup.get('tanggal_pengesahan', '...')}\nMengetahui\nKetua Program Studi,",
        bool(sup.get("kaprodi_tte", True)),
        sup["kaprodi_name"],
        f"NIP {sup['kaprodi_nip']}",
        size_pt=10.5,
        blank_lines=4,
    )


def _add_authenticity_page(doc: Document, cfg: dict[str, Any]) -> None:
    doc.add_page_break()
    inst = cfg["institution"]
    st = cfg["student"]
    rep = cfg["report"]

    p_hdr = doc.add_paragraph()
    p_hdr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_hdr.paragraph_format.line_spacing = 1.25
    p_hdr.paragraph_format.space_after = Pt(10)
    _set_run_font(
        p_hdr.add_run(
            f"{inst.get('kementerian', 'KEMENTERIAN KEUANGAN REPUBLIK INDONESIA')}\n"
            f"{inst.get('badan', 'BADAN PENDIDIKAN DAN PELATIHAN KEUANGAN')}\n"
            f"{inst.get('kampus', 'POLITEKNIK KEUANGAN NEGARA STAN')}\n"
            f"{inst.get('kota', 'TANGERANG SELATAN').upper()}"
        ),
        size_pt=12,
        bold=True,
    )

    p_ttl = doc.add_paragraph()
    p_ttl.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_ttl.paragraph_format.line_spacing = 1.25
    p_ttl.paragraph_format.space_after = Pt(14)
    _set_run_font(p_ttl.add_run("PERNYATAAN KEASLIAN\nLAPORAN MAGANG"), size_pt=12, bold=True)

    tbl = doc.add_table(rows=0, cols=3)
    rows_data = [
        ("NAMA", ":", st["name"].upper()),
        ("NOMOR POKOK MAHASISWA", ":", st["npm"].upper()),
        ("PROGRAM STUDI", ":", st["program_studi"].upper()),
        ("BIDANG STUDI / KONSENTRASI", ":", st.get("konsentrasi", "-").upper()),
        ("JUDUL LAPORAN MAGANG", ":", rep["title"].upper()),
    ]
    widths = [Cm(5.8), Cm(0.4), Cm(7.8)]
    for k, sep, v in rows_data:
        row = tbl.add_row().cells
        for idx, val in enumerate((k, sep, v)):
            row[idx].width = widths[idx]
            _set_cell_no_borders(row[idx])
            p = row[idx].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY if idx == 2 else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.line_spacing = 1.35
            p.paragraph_format.space_after = Pt(2)
            _set_run_font(p.add_run(val), size_pt=11.5)

    p_body = doc.add_paragraph()
    p_body.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_body.paragraph_format.line_spacing = 1.5
    p_body.paragraph_format.first_line_indent = Cm(0.75)
    p_body.paragraph_format.space_before = Pt(14)
    p_body.paragraph_format.space_after = Pt(20)
    _set_run_font(
        p_body.add_run(
            "Dengan ini menyatakan bahwa sesungguhnya Laporan Magang ini adalah hasil tulisan saya sendiri "
            "dan/atau tidak terdapat bagian atau keseluruhan tulisan yang saya salin atau tiru tanpa "
            "memberikan pengakuan pada penulis aslinya. Bila terbukti melakukan plagiarisme, saya siap "
            "dinyatakan tidak lulus dan dicabut gelar yang telah diberikan."
        ),
        size_pt=12,
    )

    # Materai shifted left (column 0), TTE + signature on right (column 1) so e-meterai & QR never collide
    sig = doc.add_table(rows=1, cols=2)
    sig.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0, c1 = sig.rows[0].cells
    c0.width = Cm(6.5)
    c1.width = Cm(7.5)
    _set_cell_no_borders(c0)
    _set_cell_no_borders(c1)
    c0.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    p_m = c0.paragraphs[0]
    p_m.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_m.paragraph_format.right_indent = Cm(0.8)
    _set_run_font(p_m.add_run("\n\n[Materai Rp10.000]"), size_pt=11)

    p_sig = c1.paragraphs[0]
    p_sig.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_sig.paragraph_format.line_spacing = 1.25
    _add_tte_signature_block(
        p_sig,
        f"{inst.get('kota', 'Tangerang Selatan')}, {cfg['supervisors'].get('tanggal_pengesahan', '...')}\nYang memberi pernyataan,",
        True,
        st["name"],
        f"NPM {st['npm']}",
        size_pt=12,
        blank_lines=3,
    )


def _add_front_section_title(doc: Document, title: str, add_to_toc: bool = False) -> None:
    doc.add_page_break()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_after = Pt(18)
    _set_run_font(p.add_run(title.upper()), size_pt=14, bold=True)
    if add_to_toc:
        pPr = p._p.get_or_add_pPr()
        ol = OxmlElement("w:outlineLvl")
        ol.set(qn("w:val"), "0")
        pPr.append(ol)


def _add_toc_field(doc: Document, instr: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.0
    _add_field(p, instr, size_pt=12)


def _add_body_paragraph(doc: Document, text: str, indent: bool = True, cit_engine: CitationEngine | None = None) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing = 2.0
    p.paragraph_format.first_line_indent = Cm(0.75) if indent else Cm(0)
    if cit_engine is not None:
        cit_engine.append_rich_line(p, text, size_pt=12)
    else:
        _add_formatted_runs(p, text, size_pt=12)


def _add_seq_caption(doc: Document, label: str, chapter_roman: str, title: str) -> None:
    p = doc.add_paragraph(style="Caption")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    _set_run_font(p.add_run(f"{label} {chapter_roman}."), size_pt=12, bold=None)
    _add_field(p, f"SEQ {label} \\* ARABIC \\s 1", size_pt=12, bold=None)
    _set_run_font(p.add_run(f" {title}"), size_pt=12, bold=None)


def _add_source_line(doc: Document, source: str) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.line_spacing = 1.15
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(12)
    _set_run_font(p.add_run(f"Sumber: {source}"), size_pt=10, italic=True)


def _render_markdown_table(doc: Document, lines: list[str], chapter_roman: str, caption: str | None, source: str | None) -> None:
    if caption:
        _add_seq_caption(doc, "Tabel", chapter_roman, caption)
    rows_txt = []
    for ln in lines:
        stripped = ln.strip().strip("|")
        cells = [c.strip() for c in stripped.split("|")]
        if all(re.fullmatch(r":?-+:?", c or "-") for c in cells):
            continue
        rows_txt.append(cells)
    if not rows_txt:
        return
    ncols = max(len(r) for r in rows_txt)
    tbl = doc.add_table(rows=len(rows_txt), cols=ncols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    for r_idx, r_cells in enumerate(rows_txt):
        trPr = tbl.rows[r_idx]._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))
        if r_idx == 0:
            trPr.append(OxmlElement("w:tblHeader"))
        row = tbl.rows[r_idx].cells
        for c_idx in range(ncols):
            val = r_cells[c_idx] if c_idx < len(r_cells) else ""
            cell = row[c_idx]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            _set_cell_thin_borders(cell)
            p = cell.paragraphs[0]
            p.paragraph_format.line_spacing = 1.15
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            if r_idx == 0 and len(rows_txt) > 1:
                p.paragraph_format.keep_with_next = True
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if r_idx == 0 else WD_ALIGN_PARAGRAPH.LEFT
            _add_formatted_runs(p, val, size_pt=10.5, base_bold=(r_idx == 0))
    _add_source_line(doc, source or "Diolah penulis")


def _render_markdown_body(
    doc: Document,
    md_text: str,
    base_dir: Path,
    chapter_roman: str,
    cit_engine: CitationEngine | None = None,
    num_reg: NumberingRegistry | None = None,
    ch_num: int | None = None,
    strip_heading_numbers: bool = True,
) -> None:
    lines = md_text.splitlines()
    i = 0
    pending_table_cap: str | None = None
    pending_table_src: str | None = None
    pending_fig_src: str | None = None

    active_list_kind: str | None = None
    active_list_num_id: int | None = None

    def _reset_list() -> None:
        nonlocal active_list_kind, active_list_num_id
        active_list_kind = None
        active_list_num_id = None

    while i < len(lines):
        raw = lines[i]
        s = raw.strip()
        if not s:
            i += 1
            continue

        m_cap = re.match(r"<!--\s*table-caption:\s*(.+?)\s*-->", s)
        if m_cap:
            pending_table_cap = m_cap.group(1)
            i += 1
            continue
        m_src = re.match(r"<!--\s*table-source:\s*(.+?)\s*-->", s)
        if m_src:
            pending_table_src = m_src.group(1)
            i += 1
            continue
        m_fsrc = re.match(r"<!--\s*figure-source:\s*(.+?)\s*-->", s)
        if m_fsrc:
            pending_fig_src = m_fsrc.group(1)
            i += 1
            continue
        m_lcap = re.match(r"<!--\s*lampiran-caption:\s*(.+?)\s*-->", s)
        if m_lcap:
            _reset_list()
            p_lc = doc.add_paragraph(style="Caption")
            p_lc.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p_lc.paragraph_format.line_spacing = 1.5
            p_lc.paragraph_format.space_before = Pt(12)
            p_lc.paragraph_format.space_after = Pt(6)
            p_lc.paragraph_format.keep_with_next = True
            _set_run_font(p_lcap := p_lc.add_run("Lampiran "), size_pt=12, bold=None)
            _add_field(p_lc, "SEQ Lampiran \\* ARABIC", size_pt=12, bold=None)
            _set_run_font(p_lc.add_run(f" {m_lcap.group(1).strip()}"), size_pt=12, bold=None)
            i += 1
            continue

        if re.match(r"^#\s+", s):
            _reset_list()
            i += 1
            continue

        # Headings ## .. ##### with native automatic multilevel Word numbering
        m_h = re.match(r"^(#{2,5})\s+(.+)$", s)
        if m_h:
            _reset_list()
            lvl = len(m_h.group(1))
            title = m_h.group(2).strip()
            p = doc.add_paragraph(style=f"Heading {lvl}")
            if strip_heading_numbers and ch_num is not None and 1 <= ch_num <= 6 and num_reg is not None:
                title_clean = re.sub(r"^\d+(?:\.\d+)+\.?\s+", "", title)
                if title_clean != title:
                    title = title_clean
                    _attach_num_pr(p, 100 + ch_num, ilvl=lvl - 2)
            _add_formatted_runs(p, title, size_pt=12, base_bold=(lvl <= 3))
            i += 1
            continue

        # Image ![caption](path)
        m_img = re.match(r"^!\[(.*?)\]\((.+?)\)$", s)
        if m_img:
            _reset_list()
            cap, rel = m_img.group(1).strip(), m_img.group(2).strip()
            img_path = (base_dir / rel).resolve() if not Path(rel).is_absolute() else Path(rel)
            if cap:
                _add_seq_caption(doc, "Gambar", chapter_roman, cap)
            if img_path.exists():
                p_img = doc.add_paragraph()
                p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_img.paragraph_format.keep_with_next = True
                p_img.add_run().add_picture(str(img_path), width=Cm(13.2))
            _add_source_line(doc, pending_fig_src or "Diolah penulis")
            pending_fig_src = None
            i += 1
            continue

        # Markdown Table
        if s.startswith("|") and i + 1 < len(lines) and "|" in lines[i + 1]:
            _reset_list()
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i])
                i += 1
            _render_markdown_table(doc, tbl_lines, chapter_roman, pending_table_cap, pending_table_src)
            pending_table_cap = None
            pending_table_src = None
            continue

        # Blockquote
        if s.startswith(">"):
            _reset_list()
            quote_lines = []
            while i < len(lines) and lines[i].strip().startswith(">"):
                quote_lines.append(lines[i].strip().lstrip(">").strip())
                i += 1
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.left_indent = Cm(1.0)
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(6)
            if cit_engine is not None:
                cit_engine.append_rich_line(p, " ".join(quote_lines), size_pt=12)
            else:
                _add_formatted_runs(p, " ".join(quote_lines), size_pt=12)
            continue

        # Automatic Word Numbered / Bulleted List (1), 1., a., -)
        m_li = re.match(r"^(?:([-*])|(\d+)\)|(\d+)\.|([a-z])\.)\s+(.+)$", s)
        if m_li:
            b_tok, d_paren, d_dot, a_dot, body = m_li.groups()
            if b_tok:
                kind = "bullet"
            elif d_paren:
                kind = "dec_paren"
            elif d_dot:
                kind = "dec_dot"
            else:
                kind = "alpha_dot"

            if num_reg is not None:
                if active_list_kind != kind or active_list_num_id is None:
                    active_list_kind = kind
                    active_list_num_id = num_reg.new_list(kind)
                p = doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                p.paragraph_format.line_spacing = 2.0
                _attach_num_pr(p, active_list_num_id, ilvl=0)
            else:
                p = doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                p.paragraph_format.line_spacing = 2.0
                p.paragraph_format.left_indent = Cm(1.25)
                p.paragraph_format.first_line_indent = Cm(-0.5)
                prefix_txt = "• " if b_tok else (f"{d_paren}) " if d_paren else (f"{d_dot}. " if d_dot else f"{a_dot}. "))
                _set_run_font(p.add_run(prefix_txt), size_pt=12)

            if cit_engine is not None:
                cit_engine.append_rich_line(p, body, size_pt=12)
            else:
                _add_formatted_runs(p, body, size_pt=12)
            i += 1
            continue

        # Normal paragraph
        _reset_list()
        para_lines = [s]
        i += 1
        while i < len(lines):
            nxt = lines[i].strip()
            if (
                not nxt
                or nxt.startswith(("#", "|", ">", "![", "<!--"))
                or re.match(r"^(?:[-*]|\d+[.)]|[a-z]\.)\s+", nxt)
            ):
                break
            para_lines.append(nxt)
            i += 1
        _add_body_paragraph(doc, " ".join(para_lines), indent=True, cit_engine=cit_engine)


def _add_chapter_opener(doc: Document, chapter_label: str, chapter_title: str, is_first_chapter: bool) -> None:
    sec = doc.add_section(WD_SECTION.NEW_PAGE)
    _configure_section_margins(sec, top_cm=4.0)
    _set_chapter_header_footer(sec)
    _set_page_number_format(sec, fmt="decimal", start=1 if is_first_chapter else None)

    p = doc.add_paragraph(style="Heading 1")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(99)  # 4.0cm + ~3.5cm = 7.5cm top margin on opener page
    p.paragraph_format.space_after = Pt(36)
    p.paragraph_format.line_spacing = 2.0
    _set_run_font(p.add_run(chapter_label.upper()), size_pt=14, bold=True)
    if chapter_title:
        r_br = p.add_run()
        r_br.add_break()
        _set_run_font(p.add_run(chapter_title.upper()), size_pt=14, bold=True)


def _format_apa7_entry(ref: dict[str, Any]) -> list[tuple[str, bool]]:
    authors = str(ref.get("authors", "Anonim")).strip()
    if authors and not authors.endswith("."):
        authors = f"{authors}."
    year = ref.get("year", "n.d.")
    title = ref.get("title", "")
    source = ref.get("source", "")
    url = ref.get("url", "")
    kind = ref.get("type", "book")

    segs: list[tuple[str, bool]] = [(f"{authors} ({year}). ", False)]
    if kind in ("article", "journal", "regulation"):
        segs.append((f"{title}. ", False))
        if source:
            segs.append((f"{source}.", True))
    else:
        segs.append((f"{title}. ", True))
        if source:
            segs.append((f"{source}.", False))
    if url:
        segs.append((f" {url}", False))
    return segs


def _build_numbering_xml(num_reg: NumberingRegistry) -> bytes:
    """Create valid OOXML word/numbering.xml with automatic chapter headings (101..106) and dynamic lists."""
    root = etree.Element(f"{{{W_NS}}}numbering", nsmap={"w": W_NS})

    def _make_rpr(bold: bool = False) -> etree._Element:
        rpr = etree.Element(f"{{{W_NS}}}rPr")
        rf = etree.SubElement(rpr, f"{{{W_NS}}}rFonts")
        for k in ("ascii", "hAnsi", "cs", "eastAsia"):
            rf.set(f"{{{W_NS}}}{k}", FONT_NAME)
        if bold:
            etree.SubElement(rpr, f"{{{W_NS}}}b")
        sz = etree.SubElement(rpr, f"{{{W_NS}}}sz")
        sz.set(f"{{{W_NS}}}val", "24")
        szcs = etree.SubElement(rpr, f"{{{W_NS}}}szCs")
        szcs.set(f"{{{W_NS}}}val", "24")
        col = etree.SubElement(rpr, f"{{{W_NS}}}color")
        col.set(f"{{{W_NS}}}val", "000000")
        return rpr

    def _add_abs_list(abs_id: int, num_fmt: str, lvl_text: str, bold: bool = False, left: int = 709, hang: int = 284) -> None:
        ab = etree.SubElement(root, f"{{{W_NS}}}abstractNum")
        ab.set(f"{{{W_NS}}}abstractNumId", str(abs_id))
        ml = etree.SubElement(ab, f"{{{W_NS}}}multiLevelType")
        ml.set(f"{{{W_NS}}}val", "singleLevel")
        lvl = etree.SubElement(ab, f"{{{W_NS}}}lvl")
        lvl.set(f"{{{W_NS}}}ilvl", "0")
        st = etree.SubElement(lvl, f"{{{W_NS}}}start")
        st.set(f"{{{W_NS}}}val", "1")
        nf = etree.SubElement(lvl, f"{{{W_NS}}}numFmt")
        nf.set(f"{{{W_NS}}}val", num_fmt)
        lt = etree.SubElement(lvl, f"{{{W_NS}}}lvlText")
        lt.set(f"{{{W_NS}}}val", lvl_text)
        lj = etree.SubElement(lvl, f"{{{W_NS}}}lvlJc")
        lj.set(f"{{{W_NS}}}val", "left")
        ppr = etree.SubElement(lvl, f"{{{W_NS}}}pPr")
        ind = etree.SubElement(ppr, f"{{{W_NS}}}ind")
        ind.set(f"{{{W_NS}}}left", str(left))
        ind.set(f"{{{W_NS}}}hanging", str(hang))
        lvl.append(_make_rpr(bold=bold))

    # Per-chapter heading numbering (101..106 -> abstractNumId 101..106)
    # In OOXML lvlText, %1 always references ilvl=0 counter, %2 references ilvl=1, etc.
    heading_lvl_cfg = [
        ("0", "%1", True, 567, 567),
        ("1", "%1.%2", True, 794, 794),
        ("2", "%1.%2.%3", False, 1021, 1021),
        ("3", "%1.%2.%3.%4", False, 1247, 1247),
    ]
    for ch_idx in range(1, 7):
        cid = 100 + ch_idx
        ab = etree.SubElement(root, f"{{{W_NS}}}abstractNum")
        ab.set(f"{{{W_NS}}}abstractNumId", str(cid))
        ml = etree.SubElement(ab, f"{{{W_NS}}}multiLevelType")
        ml.set(f"{{{W_NS}}}val", "multilevel")
        for ilvl, tpl, bld, l_ind, h_ind in heading_lvl_cfg:
            lvl = etree.SubElement(ab, f"{{{W_NS}}}lvl")
            lvl.set(f"{{{W_NS}}}ilvl", ilvl)
            st = etree.SubElement(lvl, f"{{{W_NS}}}start")
            st.set(f"{{{W_NS}}}val", "1")
            nf = etree.SubElement(lvl, f"{{{W_NS}}}numFmt")
            nf.set(f"{{{W_NS}}}val", "decimal")
            lt = etree.SubElement(lvl, f"{{{W_NS}}}lvlText")
            lt.set(f"{{{W_NS}}}val", f"{ch_idx}.{tpl}")
            lj = etree.SubElement(lvl, f"{{{W_NS}}}lvlJc")
            lj.set(f"{{{W_NS}}}val", "left")
            ppr = etree.SubElement(lvl, f"{{{W_NS}}}pPr")
            tabs = etree.SubElement(ppr, f"{{{W_NS}}}tabs")
            num_tab = etree.SubElement(tabs, f"{{{W_NS}}}tab")
            num_tab.set(f"{{{W_NS}}}val", "num")
            num_tab.set(f"{{{W_NS}}}pos", str(l_ind))
            ind = etree.SubElement(ppr, f"{{{W_NS}}}ind")
            ind.set(f"{{{W_NS}}}left", str(l_ind))
            ind.set(f"{{{W_NS}}}hanging", str(h_ind))
            lvl.append(_make_rpr(bold=bld))

    # Body list abstract definitions
    _add_abs_list(20, "decimal", "%1)")
    _add_abs_list(21, "decimal", "%1.")
    _add_abs_list(22, "lowerLetter", "%1.")
    _add_abs_list(23, "bullet", "•")

    # Emit num instances for chapters (101..106)
    for ch_idx in range(1, 7):
        cid = 100 + ch_idx
        ne = etree.SubElement(root, f"{{{W_NS}}}num")
        ne.set(f"{{{W_NS}}}numId", str(cid))
        ar = etree.SubElement(ne, f"{{{W_NS}}}abstractNumId")
        ar.set(f"{{{W_NS}}}val", str(cid))

    # Emit dynamic num instances for each list block with startOverride=1
    kind_to_abs = {"dec_paren": 20, "dec_dot": 21, "alpha_dot": 22, "bullet": 23}
    for nid, kind in num_reg.list_blocks:
        ne = etree.SubElement(root, f"{{{W_NS}}}num")
        ne.set(f"{{{W_NS}}}numId", str(nid))
        ar = etree.SubElement(ne, f"{{{W_NS}}}abstractNumId")
        ar.set(f"{{{W_NS}}}val", str(kind_to_abs[kind]))
        lo = etree.SubElement(ne, f"{{{W_NS}}}lvlOverride")
        lo.set(f"{{{W_NS}}}ilvl", "0")
        so = etree.SubElement(lo, f"{{{W_NS}}}startOverride")
        so.set(f"{{{W_NS}}}val", "1")

    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _finalize_package(docx_path: Path, title: str, author: str, keywords: list[str], num_reg: NumberingRegistry | None = None) -> None:
    """Lock docProps/core.xml, inject ZOTERO_PREF_1 into docProps/custom.xml, and write word/numbering.xml."""
    now_iso = dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    custom_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" '
        'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
        '<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="ZOTERO_PREF_1">'
        '<vt:lpwstr>&lt;data data-version="3" zotero-version="7.0"&gt;'
        f'&lt;session id="{_gen_cit_id()}"/&gt;'
        '&lt;style id="http://www.zotero.org/styles/apa" locale="id-ID" hasBibliography="1" bibliographyStyleHasBeenSet="1"/&gt;'
        '&lt;prefs&gt;&lt;pref name="fieldType" value="Field"/&gt;&lt;/prefs&gt;'
        "&lt;/data&gt;</vt:lpwstr></property></Properties>"
    ).encode("utf-8")

    docx_path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(delete=False, suffix=".docx", dir=str(docx_path.parent)) as tmp:
        tmp_path = Path(tmp.name)
    try:
        has_num = False
        has_custom = False
        with zipfile.ZipFile(docx_path, "r") as zin, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == "docProps/core.xml":
                    root = etree.fromstring(data)
                    dc_ns = "http://purl.org/dc/elements/1.1/"
                    cp_ns = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
                    dcterms_ns = "http://purl.org/dc/terms/"

                    def _set_el(ns: str, tag: str, val: str) -> None:
                        el = root.find(f"{{{ns}}}{tag}")
                        if el is None:
                            el = etree.SubElement(root, f"{{{ns}}}{tag}")
                        el.text = val

                    _set_el(dc_ns, "title", title)
                    _set_el(dc_ns, "creator", author)
                    _set_el(cp_ns, "lastModifiedBy", author)
                    _set_el(cp_ns, "keywords", ", ".join(keywords))
                    _set_el(dcterms_ns, "created", now_iso)
                    _set_el(dcterms_ns, "modified", now_iso)
                    lp = root.find(f"{{{cp_ns}}}lastPrinted")
                    if lp is not None:
                        root.remove(lp)
                    data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                elif item.filename == "word/numbering.xml" and num_reg is not None:
                    has_num = True
                    data = _build_numbering_xml(num_reg)
                elif item.filename == "docProps/custom.xml":
                    has_custom = True
                    data = custom_xml
                elif item.filename == "[Content_Types].xml":
                    ct_root = etree.fromstring(data)
                    ct_ns = ct_root.nsmap[None]
                    existing_parts = {el.get("PartName") for el in ct_root.findall(f"{{{ct_ns}}}Override")}
                    if num_reg is not None and "/word/numbering.xml" not in existing_parts:
                        ov = etree.SubElement(ct_root, f"{{{ct_ns}}}Override")
                        ov.set("PartName", "/word/numbering.xml")
                        ov.set("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml")
                    if "/docProps/custom.xml" not in existing_parts:
                        ov2 = etree.SubElement(ct_root, f"{{{ct_ns}}}Override")
                        ov2.set("PartName", "/docProps/custom.xml")
                        ov2.set("ContentType", "application/vnd.openxmlformats-officedocument.custom-properties+xml")
                    data = etree.tostring(ct_root, xml_declaration=True, encoding="UTF-8", standalone=True)
                elif item.filename == "word/_rels/document.xml.rels" and num_reg is not None:
                    rels_root = etree.fromstring(data)
                    rel_ns = rels_root.nsmap[None]
                    targets = {el.get("Target") for el in rels_root.findall(f"{{{rel_ns}}}Relationship")}
                    if "numbering.xml" not in targets:
                        rel = etree.SubElement(rels_root, f"{{{rel_ns}}}Relationship")
                        rel.set("Id", "rIdMagangNum")
                        rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering")
                        rel.set("Target", "numbering.xml")
                    data = etree.tostring(rels_root, xml_declaration=True, encoding="UTF-8", standalone=True)
                elif item.filename == "_rels/.rels":
                    rels_root = etree.fromstring(data)
                    rel_ns = rels_root.nsmap[None]
                    targets = {el.get("Target") for el in rels_root.findall(f"{{{rel_ns}}}Relationship")}
                    if "docProps/custom.xml" not in targets:
                        rel = etree.SubElement(rels_root, f"{{{rel_ns}}}Relationship")
                        rel.set("Id", "rIdCustomProps")
                        rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties")
                        rel.set("Target", "docProps/custom.xml")
                    data = etree.tostring(rels_root, xml_declaration=True, encoding="UTF-8", standalone=True)
                zout.writestr(item, data)

            if num_reg is not None and not has_num:
                zout.writestr("word/numbering.xml", _build_numbering_xml(num_reg))
            if not has_custom:
                zout.writestr("docProps/custom.xml", custom_xml)
        tmp_path.replace(docx_path)
    finally:
        if tmp_path.exists():
            tmp_path.unlink(missing_ok=True)


# Compatibility alias for build_forms_docx.py
def _set_core_metadata(docx_path: Path, title: str, author: str, keywords: list[str]) -> None:
    _finalize_package(docx_path, title, author, keywords, num_reg=None)


def _load_citation_engine(cfg: dict[str, Any], drafts_dir: Path) -> CitationEngine:
    provider = cfg.get("report", {}).get("citation_provider", "zotero")
    zmap_file = drafts_dir / "zotero_map.json"
    specs_file = drafts_dir / "citation_specs.json"
    if zmap_file.exists() and specs_file.exists():
        zmap = json.loads(zmap_file.read_text(encoding="utf-8"))
        specs = json.loads(specs_file.read_text(encoding="utf-8"))
        return CitationEngine(zmap, specs, provider=provider)
    refs_file = drafts_dir / "refs.json"
    if refs_file.exists():
        refs = json.loads(refs_file.read_text(encoding="utf-8"))
        texts = [p.read_text(encoding="utf-8") for p in sorted(drafts_dir.glob("*.md"))]
        zmap, specs = _synthesize_zotero_from_refs(refs, texts)
        return CitationEngine(zmap, specs, provider=provider)
    return CitationEngine({}, [], provider=provider)


def build_laporan(cfg: dict[str, Any], drafts_dir: Path, output_path: Path, logo_path: Path) -> None:
    doc = Document()
    _configure_styles(doc)
    cit_engine = _load_citation_engine(cfg, drafts_dir)
    num_reg = NumberingRegistry()

    _add_cover_page(doc, cfg, logo_path, mode="laporan")
    _add_approval_page(doc, cfg, mode="laporan")
    _add_authenticity_page(doc, cfg)

    # Kata Pengantar (supports automatic numbered gratitude items + closing signature)
    _add_front_section_title(doc, "KATA PENGANTAR", add_to_toc=True)
    kp_file = drafts_dir / "00_Kata_Pengantar.md"
    if kp_file.exists():
        _render_markdown_body(doc, kp_file.read_text(encoding="utf-8"), drafts_dir, "I", num_reg=num_reg, strip_heading_numbers=False)
    else:
        _add_body_paragraph(
            doc,
            f"Puji syukur penulis panjatkan ke hadirat Tuhan Yang Maha Esa atas terselesaikannya Laporan Magang "
            f"pada {cfg['mitra_magang']['nama_instansi']}.",
        )

    _add_front_section_title(doc, "DAFTAR ISI", add_to_toc=True)
    _add_toc_field(doc, 'TOC \\o "1-5" \\h \\z \\u')

    all_md = "\n".join(
        p.read_text(encoding="utf-8")
        for p in sorted(drafts_dir.glob("*.md"))
        if p.name not in ("00_Kata_Pengantar.md", "00_Abstrak.md")
    )
    if re.search(r"<!--\s*table-caption:", all_md) or re.search(r"^\|.+\|", all_md, re.MULTILINE):
        _add_front_section_title(doc, "DAFTAR TABEL", add_to_toc=True)
        _add_toc_field(doc, 'TOC \\h \\z \\c "Tabel"')
    if re.search(r"^!\[.+?\]\(.+?\)", all_md, re.MULTILINE):
        _add_front_section_title(doc, "DAFTAR GAMBAR", add_to_toc=True)
        _add_toc_field(doc, 'TOC \\h \\z \\c "Gambar"')
    app_file = drafts_dir / "99_Lampiran.md"
    if app_file.exists() and app_file.read_text(encoding="utf-8").strip():
        _add_front_section_title(doc, "DAFTAR LAMPIRAN", add_to_toc=True)
        _add_toc_field(doc, 'TOC \\h \\z \\c "Lampiran"')

    _add_front_section_title(doc, "ABSTRAK", add_to_toc=True)
    abs_file = drafts_dir / "00_Abstrak.md"
    if abs_file.exists():
        _render_markdown_body(doc, abs_file.read_text(encoding="utf-8"), drafts_dir, "I", num_reg=num_reg)
    else:
        _add_body_paragraph(doc, cfg["report"].get("topic_summary", "Ringkasan laporan magang."))
    kws = ", ".join(cfg["report"].get("keywords", []))
    if kws:
        p_kw = doc.add_paragraph()
        p_kw.paragraph_format.line_spacing = 1.5
        p_kw.paragraph_format.space_before = Pt(12)
        _set_run_font(p_kw.add_run("Kata kunci: "), size_pt=12, bold=True)
        _set_run_font(p_kw.add_run(kws), size_pt=12)

    chapters = cfg["report"].get("custom_chapters") or [
        {"num": 1, "title": "PENDAHULUAN", "file": "01_Bab_1_Pendahuluan.md"},
        {"num": 2, "title": "GAMBARAN UMUM PELAKSANAAN MAGANG", "file": "02_Bab_2_Gambaran_Umum.md"},
        {"num": 3, "title": "PEMBAHASAN", "file": "03_Bab_3_Pembahasan.md"},
        {"num": 4, "title": "SIMPULAN DAN SARAN", "file": "04_Bab_4_Simpulan_Saran.md"},
    ]

    for idx, ch in enumerate(chapters):
        num = int(ch["num"])
        rom = CHAPTER_ROMAN.get(num, str(num))
        _add_chapter_opener(doc, f"BAB {rom}", ch["title"], is_first_chapter=(idx == 0))
        ch_file = drafts_dir / ch["file"]
        if ch_file.exists():
            _render_markdown_body(
                doc,
                ch_file.read_text(encoding="utf-8"),
                drafts_dir,
                rom,
                cit_engine=cit_engine,
                num_reg=num_reg,
                ch_num=num,
                strip_heading_numbers=True,
            )
        else:
            _add_body_paragraph(doc, f"[Draf {ch['file']} belum dibuat.]")

    _add_chapter_opener(doc, "DAFTAR PUSTAKA", "", is_first_chapter=False)
    refs_file = drafts_dir / "refs.json"
    if refs_file.exists():
        refs = json.loads(refs_file.read_text(encoding="utf-8"))
        refs_sorted = sorted(refs, key=lambda x: x.get("authors", "").lower())
        use_zotero_bib = cit_engine.provider not in ("mendeley", "apa_static", "static")
        for idx, ref in enumerate(refs_sorted):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.space_after = Pt(12)
            p.paragraph_format.left_indent = Cm(0.75)
            p.paragraph_format.first_line_indent = Cm(-0.75)
            if idx == 0 and use_zotero_bib:
                r_b = p.add_run()
                _set_run_font(r_b, size_pt=12)
                fc_b = OxmlElement("w:fldChar")
                fc_b.set(qn("w:fldCharType"), "begin")
                r_b._r.append(fc_b)
                r_i = p.add_run()
                _set_run_font(r_i, size_pt=12)
                ins = OxmlElement("w:instrText")
                ins.set(qn("xml:space"), "preserve")
                ins.text = ' ADDIN ZOTERO_BIBL {"uncited":[],"omitted":[],"custom":[]} CSL_BIBLIOGRAPHY '
                r_i._r.append(ins)
                r_s = p.add_run()
                _set_run_font(r_s, size_pt=12)
                fc_s = OxmlElement("w:fldChar")
                fc_s.set(qn("w:fldCharType"), "separate")
                r_s._r.append(fc_s)
            for seg_txt, is_it in _format_apa7_entry(ref):
                _set_run_font(p.add_run(seg_txt), size_pt=12, italic=is_it)
            if idx == len(refs_sorted) - 1 and use_zotero_bib:
                r_e = p.add_run()
                _set_run_font(r_e, size_pt=12)
                fc_e = OxmlElement("w:fldChar")
                fc_e.set(qn("w:fldCharType"), "end")
                r_e._r.append(fc_e)
    else:
        _add_body_paragraph(doc, "[Belum ada referensi di 03. Drafts/refs.json.]", indent=False)

    if app_file.exists() and app_file.read_text(encoding="utf-8").strip():
        _add_chapter_opener(doc, "LAMPIRAN", "", is_first_chapter=False)
        _render_markdown_body(doc, app_file.read_text(encoding="utf-8"), drafts_dir, "Lampiran", cit_engine=cit_engine, num_reg=num_reg, strip_heading_numbers=False)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    _finalize_package(
        output_path,
        title=cfg["report"]["title"],
        author=cfg["student"]["name"],
        keywords=cfg["report"].get("keywords", []),
        num_reg=num_reg,
    )


def build_proposal(cfg: dict[str, Any], drafts_dir: Path, output_path: Path, logo_path: Path) -> None:
    doc = Document()
    _configure_styles(doc)
    num_reg = NumberingRegistry()
    _add_cover_page(doc, cfg, logo_path, mode="proposal")
    _add_approval_page(doc, cfg, mode="proposal")

    _add_front_section_title(doc, "DAFTAR ISI", add_to_toc=True)
    _add_toc_field(doc, 'TOC \\o "1-4" \\h \\z \\u')

    sec = doc.add_section(WD_SECTION.NEW_PAGE)
    _configure_section_margins(sec, top_cm=4.0)
    _set_page_number_format(sec, fmt="decimal", start=1)
    _set_top_right_page_number(sec)

    prop_file = drafts_dir / "optional_proposal" / "Proposal_Magang.md"
    if prop_file.exists():
        _render_markdown_body(doc, prop_file.read_text(encoding="utf-8"), drafts_dir / "optional_proposal", "I", num_reg=num_reg, strip_heading_numbers=False)
    else:
        for heading in ("1. Latar Belakang", "2. Tujuan", "3. Manfaat", "4. Mitra Magang", "5. Kontingensi"):
            p = doc.add_paragraph(style="Heading 2")
            _set_run_font(p.add_run(heading), size_pt=12, bold=True)
            _add_body_paragraph(doc, f"[Isi bagian {heading} di 03. Drafts/optional_proposal/Proposal_Magang.md.]")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    _finalize_package(
        output_path,
        title=f"Proposal Magang - {cfg['report']['title']}",
        author=cfg["student"]["name"],
        keywords=cfg["report"].get("keywords", []),
        num_reg=num_reg,
    )


def main() -> int:
    parser = argparse.ArgumentParser(description="Build Laporan Magang / Proposal Magang .docx per KEP-276/PKN/2025")
    parser.add_argument("--config", type=Path, default=Path("magang_config.json"))
    parser.add_argument("--drafts", type=Path, default=Path("03. Drafts"))
    parser.add_argument("--output", type=Path, default=Path("04. Output/Laporan_Magang.docx"))
    parser.add_argument("--mode", choices=("laporan", "proposal"), default="laporan")
    parser.add_argument("--force", action="store_true", help="Overwrite existing manually edited or untracked output DOCX after user confirmation")
    args = parser.parse_args()

    root = Path(__file__).resolve().parent.parent
    scripts_dir = str(Path(__file__).resolve().parent)
    if scripts_dir not in sys.path:
        sys.path.insert(0, scripts_dir)
    from output_guard import check_overwrite_allowed, record_output

    cfg_path = args.config.resolve() if args.config.exists() else args.config
    ws_root = cfg_path.parent if cfg_path.exists() else root
    check_overwrite_allowed(args.output, workspace_root=ws_root, force=args.force)

    cfg = json.loads(args.config.read_text(encoding="utf-8"))
    logo_off = root / "templates" / "assets" / "logo_pknstan_official.jpg"
    logo_bw = root / "templates" / "assets" / "logo_pknstan_bw.png"
    logo = logo_off if logo_off.exists() else (logo_bw if logo_bw.exists() else root / "templates" / "assets" / "logo_pknstan.png")

    if args.mode == "proposal":
        build_proposal(cfg, args.drafts, args.output, logo)
    else:
        build_laporan(cfg, args.drafts, args.output, logo)

    record_output(args.output, workspace_root=ws_root, generator=f"build_magang_docx.py:{args.mode}")
    print(f"BUILT_DOCX: {args.output.resolve()}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
