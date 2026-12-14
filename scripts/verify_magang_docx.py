#!/usr/bin/env python3
"""Verify Laporan Magang .docx compliance against KEP-276/PKN/2025."""
from __future__ import annotations

import argparse
import re
import zipfile
from pathlib import Path
from docx import Document
from lxml import etree

PRONOUN_RE = re.compile(r"\b(saya|aku|kami|kita|anda|kamu|engkau)\b", re.IGNORECASE)
DC_NS = "http://purl.org/dc/elements/1.1/"
CP_NS = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"


def verify_docx(docx_path: Path, expected_author: str = "") -> list[str]:
    errors: list[str] = []
    if not docx_path.exists():
        return [f"File not found: {docx_path}"]

    doc = Document(str(docx_path))

    # 1. Check margins on every section
    for idx, sec in enumerate(doc.sections):
        left = round(sec.left_margin.cm, 2)
        right = round(sec.right_margin.cm, 2)
        top = round(sec.top_margin.cm, 2)
        bot = round(sec.bottom_margin.cm, 2)
        if (left, right, top, bot) != (4.0, 3.0, 4.0, 3.0):
            errors.append(f"Section {idx} margins expected (4.0,3.0,4.0,3.0) cm, got {(left,right,top,bot)}")

    # 2. Scan paragraphs for stray '#', banned pronouns (after ABSTRAK), etc.
    in_main_body = False
    has_bab1 = False
    for p in doc.paragraphs:
        txt = p.text.strip()
        if not txt:
            continue
        if txt.startswith("# "):
            errors.append(f"Stray Markdown H1 found: {txt[:60]}")
        if "BAB I" in txt:
            in_main_body = True
            has_bab1 = True
        if in_main_body and "DAFTAR PUSTAKA" not in txt:
            m = PRONOUN_RE.search(txt)
            if m:
                errors.append(f"Banned pronoun '{m.group(0)}' in main body: {txt[:80]}")

    if not has_bab1:
        errors.append("Missing BAB I chapter opener.")

    # 3. Check core.xml metadata & TOC field presence
    with zipfile.ZipFile(docx_path, "r") as zf:
        core_xml = etree.fromstring(zf.read("docProps/core.xml"))
        creator = (core_xml.findtext(f"{{{DC_NS}}}creator") or "").strip()
        lmb = (core_xml.findtext(f"{{{CP_NS}}}lastModifiedBy") or "").strip()
        if "python" in creator.lower() or "python" in lmb.lower():
            errors.append(f"Metadata leak ('python') found: creator={creator!r}, lastModifiedBy={lmb!r}")
        if expected_author:
            if creator != expected_author:
                errors.append(f"creator={creator!r} != expected_author={expected_author!r}")
            if lmb != expected_author:
                errors.append(f"lastModifiedBy={lmb!r} != expected_author={expected_author!r}")

        doc_xml = zf.read("word/document.xml").decode("utf-8", errors="ignore")
        if "TOC" not in doc_xml:
            errors.append("Missing TOC field in document.xml.")
        doc_tree = etree.fromstring(zf.read("word/document.xml"))
        w_ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
        h2_missing_num = []
        tof_lampiran = []
        for p_el in doc_tree.findall(f".//{w_ns}p"):
            ppr = p_el.find(f"{w_ns}pPr")
            pstyle = ppr.find(f"{w_ns}pStyle").get(f"{w_ns}val", "") if ppr is not None and ppr.find(f"{w_ns}pStyle") is not None else ""
            if pstyle == "Heading2" and (ppr is None or ppr.find(f"{w_ns}numPr") is None):
                txt_h = "".join(p_el.itertext()).strip()
                if txt_h:
                    h2_missing_num.append(txt_h[:60])
            if pstyle == "TableofFigures":
                t_tof = "".join(p_el.itertext()).strip()
                if t_tof.startswith("Lampiran "):
                    tof_lampiran.append(t_tof)
        if h2_missing_num:
            errors.append(f"Heading2 missing automatic Word numPr: {h2_missing_num[:3]}")
        if "word/numbering.xml" in zf.namelist():
            num_tree = etree.fromstring(zf.read("word/numbering.xml"))
            bad_lvls = [
                el.get(f"{w_ns}val")
                for el in num_tree.findall(f".//{w_ns}lvl[@{w_ns}ilvl='0']/{w_ns}lvlText")
                if "%2" in (el.get(f"{w_ns}val") or "")
            ]
            if bad_lvls:
                errors.append(f"Invalid OOXML ilvl=0 lvlText referencing %2: {bad_lvls}")
        lamp_nums = [m.group(1) for s in tof_lampiran if (m := re.match(r"Lampiran\s+(\d+)", s))]
        if len(lamp_nums) >= 2 and len(set(lamp_nums)) == 1:
            errors.append(f"Duplicate Lampiran sequence number in DAFTAR LAMPIRAN: {lamp_nums}")
        z_items = doc_xml.count("ZOTERO_ITEM CSL_CITATION")
        z_bib = doc_xml.count("ZOTERO_BIBL")
        print(f"ZOTERO_FIELDS: citations={z_items}, bibliography={z_bib}")

    return errors


def main() -> int:
    parser = argparse.ArgumentParser(description="Verify Laporan Magang .docx against KEP-276/PKN/2025")
    parser.add_argument("docx", type=Path, help="Path to .docx file")
    parser.add_argument("--expected-author", type=str, default="", help="Expected student author name in core.xml")
    args = parser.parse_args()

    errs = verify_docx(args.docx, expected_author=args.expected_author)
    if errs:
        print(f"[FAIL] {args.docx.name}: {len(errs)} issue(s):")
        for e in errs:
            print(f"  - {e}")
        return 1
    print(f"[PASS] {args.docx.name}: All KEP-276/PKN/2025 structural, pronoun, and metadata checks passed.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
