#!/usr/bin/env python3
"""Build all official KEP-276/PKN/2025 administrative & assessment forms (.docx):
- Lampiran C : Lembar Penilaian RPL Pengalaman Kerja - Magang I (Form Asesor)
- Lampiran D : Lembar Penilaian Presentasi dan Laporan Magang - Magang II (Form DPM)
- Lampiran E : Lembar Penilaian Magang IDAKA - Magang II (Form PL)
- Lampiran G : Formulir Peminatan Magang
- Lampiran H : Format Logbook Mahasiswa
- Lampiran I : Format Lembar Konsultasi Magang (DPM & PL, Realisasi/Rencana split rows)
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

from build_magang_docx import _set_core_metadata

BLACK = RGBColor(0, 0, 0)
FORM_FONT = "Arial"

PLACEHOLDER_KEYS = ("[belum diisi]", "[student", "[advisor", "[nama", "placeholder")


def _is_unset(val: str | None) -> bool:
    s = (val or "").strip()
    if not s:
        return True
    low = s.lower()
    return any(k in low for k in PLACEHOLDER_KEYS)


def _set_form_font(
    run,
    size_pt: float = 10.0,
    bold: bool = False,
    italic: bool = False,
    color: RGBColor = BLACK,
) -> None:
    run.font.name = FORM_FONT
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("ascii", "eastAsia", "hAnsi", "cs"):
        rFonts.set(qn(f"w:{attr}"), FORM_FONT)


def _init_form_doc(margin_lr_cm: float = 2.2, margin_tb_cm: float = 1.8) -> Document:
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.left_margin = Cm(margin_lr_cm)
    sec.right_margin = Cm(margin_lr_cm)
    sec.top_margin = Cm(margin_tb_cm)
    sec.bottom_margin = Cm(margin_tb_cm)
    normal = doc.styles["Normal"]
    normal.font.name = FORM_FONT
    normal.font.size = Pt(10)
    normal.font.color.rgb = BLACK
    return doc


TBL_PR_ORDER = [
    "w:tblStyle",
    "w:tblpPr",
    "w:tblOverlap",
    "w:bidiVisual",
    "w:tblW",
    "w:jc",
    "w:tblCellSpacing",
    "w:tblInd",
    "w:tblBorders",
    "w:shd",
    "w:tblLayout",
    "w:tblCellMar",
    "w:tblLook",
]

TC_PR_ORDER = [
    "w:tcW",
    "w:gridSpan",
    "w:hMerge",
    "w:vMerge",
    "w:tcBorders",
    "w:shd",
    "w:noWrap",
    "w:tcMar",
    "w:textDirection",
    "w:tcFitText",
    "w:vAlign",
]


def _insert_in_order(parent, el, tag_name: str, order: list[str]) -> None:
    """Replace existing child with same tag and insert in valid OOXML schema order."""
    old = parent.find(qn(tag_name))
    if old is not None:
        parent.remove(old)
    try:
        idx = order.index(tag_name)
    except ValueError:
        parent.append(el)
        return
    for later_tag in order[idx + 1 :]:
        anchor = parent.find(qn(later_tag))
        if anchor is not None:
            anchor.addprevious(el)
            return
    parent.append(el)


def _set_table_fixed(table, col_widths_cm: list[float]) -> None:
    table.autofit = False
    tblPr = table._tbl.tblPr
    _insert_in_order(tblPr, parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'), "w:tblLayout", TBL_PR_ORDER)
    tblGrid = table._tbl.tblGrid
    if tblGrid is not None:
        for gc, w_cm in zip(tblGrid.iterchildren(), col_widths_cm):
            gc.set(qn("w:w"), str(int(round(w_cm * 566.9291))))
    for row in table.rows:
        for idx, w_cm in enumerate(col_widths_cm):
            row.cells[idx].width = Cm(w_cm)


def _set_table_borders(table, sz: int = 4, color: str = "000000") -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        "</w:tblBorders>"
    )
    _insert_in_order(tblPr, borders, "w:tblBorders", TBL_PR_ORDER)


def _set_cell_borders(
    cell,
    top: str = 'w:val="single" w:sz="4" w:space="0" w:color="000000"',
    left: str = 'w:val="single" w:sz="4" w:space="0" w:color="000000"',
    bottom: str = 'w:val="single" w:sz="4" w:space="0" w:color="000000"',
    right: str = 'w:val="single" w:sz="4" w:space="0" w:color="000000"',
) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    bdr = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f"<w:top {top}/><w:left {left}/><w:bottom {bottom}/><w:right {right}/>"
        "</w:tcBorders>"
    )
    _insert_in_order(tcPr, bdr, "w:tcBorders", TC_PR_ORDER)


def _cell_shading(cell, hex_color: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{hex_color}"/>')
    _insert_in_order(tcPr, shd, "w:shd", TC_PR_ORDER)


def _cell_margins(cell, top_dxa: int = 55, bottom_dxa: int = 55, left_dxa: int = 90, right_dxa: int = 90) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    mar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:top w:w="{top_dxa}" w:type="dxa"/>'
        f'<w:left w:w="{left_dxa}" w:type="dxa"/>'
        f'<w:bottom w:w="{bottom_dxa}" w:type="dxa"/>'
        f'<w:right w:w="{right_dxa}" w:type="dxa"/>'
        "</w:tcMar>"
    )
    _insert_in_order(tcPr, mar, "w:tcMar", TC_PR_ORDER)


def _row_flags(row, is_header: bool = False, cant_split: bool = True, min_height_cm: float | None = None) -> None:
    trPr = row._tr.get_or_add_trPr()
    if is_header and trPr.find(qn("w:tblHeader")) is None:
        trPr.append(OxmlElement("w:tblHeader"))
    if cant_split and trPr.find(qn("w:cantSplit")) is None:
        trPr.append(OxmlElement("w:cantSplit"))
    if min_height_cm is not None:
        old = trPr.find(qn("w:trHeight"))
        if old is not None:
            trPr.remove(old)
        dxa = int(round(min_height_cm * 566.9291))
        trPr.append(parse_xml(f'<w:trHeight {nsdecls("w")} w:val="{dxa}" w:hRule="atLeast"/>'))


def _fill_cell(
    cell,
    text: str,
    size_pt: float = 9.5,
    bold: bool = False,
    italic: bool = False,
    align=WD_ALIGN_PARAGRAPH.LEFT,
    valign=WD_ALIGN_VERTICAL.CENTER,
    line_spacing: float = 1.12,
    pad: tuple[int, int, int, int] = (55, 55, 90, 90),
) -> None:
    cell.vertical_alignment = valign
    _cell_margins(cell, *pad)
    paras = [p for p in (text or "").split("\n\n")]
    if not paras:
        paras = [""]
    for idx, block in enumerate(paras):
        p = cell.paragraphs[0] if idx == 0 else cell.add_paragraph()
        p.alignment = align
        pf = p.paragraph_format
        pf.first_line_indent = Cm(0)
        pf.left_indent = Cm(0)
        pf.right_indent = Cm(0)
        pf.space_before = Pt(0)
        pf.space_after = Pt(3 if idx < len(paras) - 1 else 0)
        pf.line_spacing = line_spacing
        lines = block.split("\n")
        for li, line in enumerate(lines):
            if li > 0:
                p.add_run().add_break()
            toks = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", line)
            for tok in toks:
                if not tok:
                    continue
                if tok.startswith("**") and tok.endswith("**"):
                    _set_form_font(p.add_run(tok[2:-2]), size_pt=size_pt, bold=True, italic=italic)
                elif tok.startswith("*") and tok.endswith("*"):
                    _set_form_font(p.add_run(tok[1:-1]), size_pt=size_pt, bold=bold, italic=True)
                else:
                    _set_form_font(p.add_run(tok), size_pt=size_pt, bold=bold, italic=italic)


def _add_nested_kv(cell, pairs: list[tuple[str, str]], col_w: tuple[float, float, float] = (3.8, 0.4, 11.4), size_pt: float = 10.0) -> None:
    """Render clean aligned 'Label : Value' rows inside an outer bordered header cell."""
    _cell_margins(cell, 70, 70, 100, 100)
    cell.paragraphs[0].paragraph_format.space_before = Pt(0)
    cell.paragraphs[0].paragraph_format.space_after = Pt(0)
    # Remove extra empty line spacing on container paragraph by making font tiny
    _set_form_font(cell.paragraphs[0].add_run(""), size_pt=1.0)
    sub = cell.add_table(rows=len(pairs), cols=3)
    sub.alignment = WD_TABLE_ALIGNMENT.LEFT
    none_bdr = 'w:val="none"'
    for r_i, (k, v) in enumerate(pairs):
        _row_flags(sub.rows[r_i], cant_split=True, min_height_cm=0.45)
        for c_i, txt in enumerate((k, ":", v)):
            c = sub.rows[r_i].cells[c_i]
            _set_cell_borders(c, none_bdr, none_bdr, none_bdr, none_bdr)
            _fill_cell(c, txt, size_pt=size_pt, bold=False, pad=(15, 15, 20, 20))
    _set_table_fixed(sub, list(col_w))


def _load_json(path: Path) -> Any:
    return json.loads(path.read_text(encoding="utf-8-sig"))


def _merge_v(cells: list[Any]) -> None:
    if len(cells) <= 1:
        return
    base = cells[0]
    for nxt in cells[1:]:
        base.merge(nxt)


def _add_assessment_identity_block(
    tbl,
    badge: str,
    title: str,
    id_pairs: list[tuple[str, str]],
    total_cols: int,
) -> None:
    """Populate top badge row, title banner row, and 6 identity rows matching KEP-276 Lampiran C/D/E."""
    none_b = 'w:val="none"'
    thin_b = 'w:val="single" w:sz="4" w:space="0" w:color="000000"'
    light_b = 'w:val="single" w:sz="4" w:space="0" w:color="D9D9D9"'

    # Row 0: Form Badge on last column
    r0 = tbl.add_row()
    _row_flags(r0, cant_split=True, min_height_cm=0.45)
    if total_cols > 2:
        _merge_v(r0.cells[: total_cols - 1])
    for ci in range(total_cols - 1):
        _set_cell_borders(r0.cells[ci], thin_b, thin_b if ci == 0 else none_b, thin_b, thin_b if ci == total_cols - 2 else none_b)
        _fill_cell(r0.cells[ci], "", size_pt=8.5, pad=(15, 15, 50, 50))
    c_badge = r0.cells[-1]
    _set_cell_borders(c_badge, thin_b, thin_b, thin_b, thin_b)
    _fill_cell(c_badge, badge, size_pt=8.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, pad=(15, 15, 35, 35))

    # Row 1: Title spanning all columns
    r1 = tbl.add_row()
    _row_flags(r1, cant_split=True, min_height_cm=0.52)
    c_title = r1.cells[0]
    for c in r1.cells[1:]:
        c_title.merge(c)
    _set_cell_borders(c_title, thin_b, thin_b, thin_b, thin_b)
    _fill_cell(c_title, title, size_pt=9.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, pad=(30, 30, 50, 50))

    # Identity rows (6 rows): cols[0..1] label, cols[2..end] ": Value"
    for r_i, (lbl, val) in enumerate(id_pairs):
        rr = tbl.add_row()
        _row_flags(rr, cant_split=True, min_height_cm=0.40)
        c_lbl = rr.cells[0]
        if total_cols >= 3:
            c_lbl.merge(rr.cells[1])
        c_val = rr.cells[2] if total_cols >= 3 else rr.cells[1]
        for c in rr.cells[3:]:
            c_val.merge(c)
        top_b = light_b if r_i > 0 else thin_b
        bot_b = thin_b if r_i == len(id_pairs) - 1 else light_b
        _set_cell_borders(c_lbl, top_b, thin_b, bot_b, light_b)
        _set_cell_borders(c_val, top_b, light_b, bot_b, thin_b)
        _fill_cell(c_lbl, lbl, size_pt=8.5, pad=(15, 15, 65, 35))
        _fill_cell(c_val, f":  {val}", size_pt=8.5, pad=(15, 15, 35, 65))


def _add_assessment_signature_rows(
    tbl,
    total_cols: int,
    sign_col_start: int,
    date_line: str,
    role_line: str,
    signer_name: str,
    signer_nip: str,
) -> None:
    thin_b = 'w:val="single" w:sz="4" w:space="0" w:color="000000"'
    light_b = 'w:val="single" w:sz="4" w:space="0" w:color="D9D9D9"'
    lines = [
        date_line,
        role_line,
        "",
        "",
        signer_name or "Nama",
        f"NIP {signer_nip}" if signer_nip else "NIP",
    ]
    for li, txt in enumerate(lines):
        rr = tbl.add_row()
        _row_flags(rr, cant_split=True, min_height_cm=0.45 if li in (2, 3) else 0.38)
        c_left = rr.cells[0]
        for c in rr.cells[1:sign_col_start]:
            c_left.merge(c)
        c_right = rr.cells[sign_col_start]
        for c in rr.cells[sign_col_start + 1 :]:
            c_right.merge(c)
        top_b = thin_b if li == 0 else light_b
        bot_b = thin_b if li == len(lines) - 1 else light_b
        _set_cell_borders(c_left, top_b, thin_b, bot_b, light_b)
        _set_cell_borders(c_right, top_b, light_b, bot_b, thin_b)
        _fill_cell(c_left, "", size_pt=8.5, pad=(12, 12, 50, 35))
        _fill_cell(c_right, txt, size_pt=8.5, bold=False, pad=(12, 12, 35, 65))


def _cpmk_scope_groups(catalog: dict[str, Any]) -> tuple[list[dict[str, Any]], list[tuple[int, int, str]]]:
    """Return official 20 CPMKs plus exact row spans matching Lampiran C & E merged Konsentrasi column."""
    items = catalog["cpmk"]
    # Groups (1-based CPMK id start, end inclusive, official KEP-276 text, italic)
    spans = [
        (1, 1, "Semua"),
        (2, 2, "Semua"),
        (3, 3, "Semua"),
        (4, 4, "Semua"),
        (5, 5, "Semua"),
        (6, 6, "Semua"),
        (7, 7, "Mandatory semua konsentrasi"),
        (8, 8, "Mandatory semua konsentrasi"),
        (9, 9, "Semua"),
        (10, 10, "Semua"),
        (11, 11, "Semua"),
        (12, 13, "Wajib terpenuhi salah satunya"),
        (14, 14, "Semua"),
        (15, 16, "Wajib terpenuhi salah satunya untuk konsentrasi audit"),
        (17, 18, "Wajib terpenuhi salah satunya untuk konsentrasi PPPN"),
        (19, 20, "Wajib terpenuhi salah satunya untuk konsentrasi Sisfo"),
    ]
    return items, spans


def build_peminatan(cfg: dict[str, Any], data_path: Path, out_path: Path) -> None:
    """Lampiran G KEP-276/PKN/2025 - Formulir Peminatan Magang (2-column full bordered form)."""
    doc = _init_form_doc(margin_lr_cm=2.5, margin_tb_cm=2.2)
    st, mitra, rep = cfg["student"], cfg["mitra_magang"], cfg["report"]
    extra = _load_json(data_path) if data_path.exists() else {}

    p_t = doc.add_paragraph()
    p_t.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_t.paragraph_format.space_before = Pt(0)
    p_t.paragraph_format.space_after = Pt(10)
    _set_form_font(p_t.add_run("FORMULIR PEMINATAN MAGANG"), size_pt=11.0, bold=True)

    rows = [
        ("Nama Mahasiswa", extra.get("nama") or st["name"]),
        ("NIM", extra.get("nim") or st["npm"]),
        ("Program Studi/Kelas", extra.get("prodi_kelas") or f"{st['program_studi']} / {st.get('kelas', '-')}"),
        ("Topik yang diminati", extra.get("topik") or rep["title"]),
        ("Jenis Instansi/lokasi (Alternatif 1)", extra.get("alt1_jenis", "Instansi Pemerintah / Kementerian")),
        ("Nama Kantor (Alternatif 1)", extra.get("alt1_kantor") or f"{mitra['nama_instansi']} - {mitra.get('unit_divisi', '')}".strip(" -")),
        ("Alamat Kantor (Alternatif 1)", extra.get("alt1_alamat") or mitra.get("alamat", "-")),
        ("Jenis Instansi/lokasi (Alternatif 2)", extra.get("alt2_jenis", "-")),
        ("Nama Kantor (Alternatif 2)", extra.get("alt2_kantor", "-")),
        ("Alamat Kantor (Alternatif 2)", extra.get("alt2_alamat", "-")),
        ("Keterangan/catatan", extra.get("catatan") or rep.get("topic_summary", "-")),
    ]

    tbl = doc.add_table(rows=len(rows), cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(tbl, sz=4, color="000000")
    for idx, (k, v) in enumerate(rows):
        _row_flags(tbl.rows[idx], cant_split=True, min_height_cm=0.72)
        _fill_cell(tbl.rows[idx].cells[0], k, size_pt=10.0, pad=(65, 65, 95, 95))
        _fill_cell(tbl.rows[idx].cells[1], f": {v}", size_pt=10.0, pad=(65, 65, 95, 95))
    _set_table_fixed(tbl, [6.3, 9.7])

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    _set_core_metadata(out_path, "Formulir Peminatan Magang", st["name"], ["Peminatan", "Magang"])


def build_logbook(cfg: dict[str, Any], data_path: Path, out_path: Path) -> None:
    """Lampiran H KEP-276/PKN/2025 - Format Logbook Mahasiswa (6-column campus layout)."""
    doc = _init_form_doc(margin_lr_cm=2.0, margin_tb_cm=1.8)
    st, mitra, sup = cfg["student"], cfg["mitra_magang"], cfg["supervisors"]

    p_t = doc.add_paragraph()
    p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_t.paragraph_format.space_before = Pt(0)
    p_t.paragraph_format.space_after = Pt(10)
    _set_form_font(p_t.add_run("LOGBOOK AKTIVITAS MAGANG MAHASISWA\nPOLITEKNIK KEUANGAN NEGARA STAN"), size_pt=11.0, bold=True)

    entries = _load_json(data_path) if data_path.exists() else [
        {"no": 1, "tanggal": "13 Nov 2026", "hadir": "Y", "uraian": "Orientasi unit kerja mitra magang dan pengenalan proses bisnis.", "output": "Ringkasan alur kerja unit."}
    ]

    mitra_label = f"{mitra['nama_instansi']} ({mitra['unit_divisi']})" if mitra.get("unit_divisi") else mitra["nama_instansi"]
    tbl_id = doc.add_table(rows=1, cols=1)
    tbl_id.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(tbl_id, sz=4, color="000000")
    _row_flags(tbl_id.rows[0], cant_split=True)
    _add_nested_kv(
        tbl_id.rows[0].cells[0],
        [
            ("Nama Mahasiswa", st["name"]),
            ("NIM", st["npm"]),
            ("Mitra Magang", mitra_label),
            ("Nama DPM", sup["dpm_name"]),
            ("Nama PL", sup["pl_name"]),
        ],
        col_w=(3.2, 0.35, 13.05),
        size_pt=9.5,
    )
    _set_table_fixed(tbl_id, [17.0])

    p_gap = doc.add_paragraph()
    p_gap.paragraph_format.space_before = Pt(0)
    p_gap.paragraph_format.space_after = Pt(4)
    p_gap.paragraph_format.line_spacing = 1.0
    _set_form_font(p_gap.add_run(""), size_pt=2.0)

    tbl = doc.add_table(rows=1 + max(len(entries), 1), cols=6)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(tbl, sz=4, color="000000")

    # Row 0 of data table: guaranteed repeated header on multi-page Logbooks
    _row_flags(tbl.rows[0], is_header=True, cant_split=True, min_height_cm=0.80)
    headers = ["No", "Tanggal", "Hadir\n(Y/T)", "Uraian Kegiatan", "Output/Hasil", "Paraf\nPL"]
    for idx, h_txt in enumerate(headers):
        c = tbl.rows[0].cells[idx]
        _cell_shading(c, "D9D9D9")
        _fill_cell(c, h_txt, size_pt=9.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, line_spacing=1.08, pad=(70, 70, 60, 60))

    for ri, ent in enumerate(entries, 1):
        _row_flags(tbl.rows[ri], cant_split=True, min_height_cm=0.72)
        no_val = str(ent.get("no") if ent.get("no") is not None else ri)
        hadir_val = str(ent.get("hadir") or "Y").strip()
        vals = [no_val, ent.get("tanggal", ""), hadir_val, ent.get("uraian", ""), ent.get("output", ""), ent.get("paraf", "")]
        for ci, val in enumerate(vals):
            is_center = ci in (0, 1, 2, 5)
            _fill_cell(
                tbl.rows[ri].cells[ci],
                val,
                size_pt=8.8 if ci == 1 else 8.9 if ci in (3, 4) else 9.0,
                align=WD_ALIGN_PARAGRAPH.CENTER if is_center else WD_ALIGN_PARAGRAPH.LEFT,
                valign=WD_ALIGN_VERTICAL.CENTER if is_center else WD_ALIGN_VERTICAL.TOP,
                line_spacing=1.14,
                pad=(65, 65, 50 if is_center else 85, 50 if is_center else 85),
            )

    _set_table_fixed(tbl, [0.85, 2.25, 1.55, 6.45, 4.25, 1.65])
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    _set_core_metadata(out_path, "Logbook Aktivitas Magang", st["name"], ["Logbook", "Magang"])


def _normalize_konsultasi_rows(meetings: list[dict[str, Any]]) -> list[tuple[str, list[tuple[str, str]]]]:
    """Normalize either structured (rencana/realisasi) or legacy flat consultation logs into Lampiran I rows."""
    normalized: list[tuple[str, list[tuple[str, str]]]] = []
    for idx, m in enumerate(meetings):
        pert = str(m.get("pertemuan") or (idx + 1)).strip()
        tgl = str(m.get("tanggal") or "").strip()
        label = f"{pert} /\n{tgl}" if tgl else f"{pert}/...."

        sub_items: list[tuple[str, str]] = []
        if "realisasi" in m or "rencana" in m:
            real_txt = (m.get("realisasi") or "").strip()
            renc_txt = (m.get("rencana") or "").strip()
            if real_txt:
                prev_rom = m.get("realisasi_label") or f"Realisasi-{idx if idx > 0 else 1}:"
                sub_items.append((prev_rom, real_txt))
            if renc_txt:
                cur_rom = m.get("rencana_label") or f"Rencana-{pert}:"
                sub_items.append((cur_rom, renc_txt))
            if not sub_items:
                sub_items.append((f"Rencana-{pert}:", ""))
        else:
            keg = (m.get("kegiatan") or "").strip()
            ur = (m.get("uraian") or "").strip()
            sub_items.append((keg or f"Pertemuan {pert}:", ur))
        normalized.append((label, sub_items))
    return normalized


def build_konsultasi(
    cfg: dict[str, Any],
    data_path: Path,
    out_path: Path,
    role_label: str,
    pembimbing_name: str,
    pembimbing_nip: str = "",
) -> None:
    """Lampiran I KEP-276/PKN/2025 - Format Lembar Konsultasi Magang (split Realisasi/Rencana rows + Catatan/Sign box)."""
    doc = _init_form_doc(margin_lr_cm=2.2, margin_tb_cm=2.0)
    st, mitra = cfg["student"], cfg["mitra_magang"]

    p_t = doc.add_paragraph()
    p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_t.paragraph_format.space_before = Pt(0)
    p_t.paragraph_format.space_after = Pt(10)
    _set_form_font(
        p_t.add_run(f"LEMBAR KONSULTASI MAGANG ({role_label.upper()})\nPOLITEKNIK KEUANGAN NEGARA STAN"),
        size_pt=11.0,
        bold=True,
    )

    raw_data = _load_json(data_path) if data_path.exists() else [
        {"pertemuan": "I", "tanggal": "18 Nov 2026", "rencana_label": "Rencana-I:", "rencana": "Penentuan topik kajian, pemetaan 15+ CPMK, dan penyusunan kerangka Bab I-II."},
        {"pertemuan": "II", "tanggal": "10 Des 2026", "realisasi_label": "Realisasi-I:", "realisasi": "Persetujuan topik kajian, 15+ CPMK terpetakan, dan draf Bab I-II selesai.", "rencana_label": "Rencana-II:", "rencana": "Pengumpulan data unit dan penyusunan Bab III Analisis."},
        {"pertemuan": "III", "tanggal": "15 Jan 2027", "realisasi_label": "Realisasi-II:", "realisasi": "Data agregat unit terkumpul dan draf Bab III selesai direviu.", "rencana_label": "Rencana-III:", "rencana": "Penajaman rekomendasi, Bab IV, Lampiran, serta cek sitasi dan anti-plagiasi."},
        {"pertemuan": "IV", "tanggal": "10 Feb 2027", "realisasi_label": "Realisasi-III:", "realisasi": "Laporan Magang lengkap (Bab I-IV), Lampiran, dan deck paparan siap presentasi."},
    ]
    if isinstance(raw_data, dict):
        meetings = raw_data.get("meetings") or raw_data.get("pertemuan") or []
        catatan_text = (raw_data.get("catatan") or "").strip()
    else:
        meetings = raw_data
        catatan_text = ""

    if len(meetings) < 4:
        print(f"WARNING: Konsultasi {role_label} baru {len(meetings)} kali (syarat lulus KEP-276/PKN/2025 minimal 4 kali).")

    norm_rows = _normalize_konsultasi_rows(meetings)
    total_subrows = sum(len(subs) for _, subs in norm_rows)

    tbl = doc.add_table(rows=2 + max(total_subrows, 1), cols=4)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(tbl, sz=4, color="000000")

    # Row 0: Merged identity header
    _row_flags(tbl.rows[0], cant_split=True)
    banner = tbl.rows[0].cells[0]
    banner.merge(tbl.rows[0].cells[3])
    _add_nested_kv(
        banner,
        [
            ("Nama Mahasiswa", st["name"]),
            ("NIM", st["npm"]),
            ("Mitra Magang", f"{mitra['nama_instansi']} ({mitra['unit_divisi']})"),
            ("Nama Pembimbing", pembimbing_name),
        ],
        col_w=(3.6, 0.35, 12.05),
        size_pt=10.0,
    )

    # Row 1: Shaded header row
    _row_flags(tbl.rows[1], is_header=True, cant_split=True, min_height_cm=0.8)
    headers = ["Pertemuan Ke-/\nTanggal", "Kegiatan", "Uraian/Keterangan", "Paraf\nPembimbing"]
    for ci, h_txt in enumerate(headers):
        c = tbl.rows[1].cells[ci]
        _cell_shading(c, "D9D9D9")
        _fill_cell(c, h_txt, size_pt=9.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, pad=(55, 55, 65, 65))

    cur_row = 2
    for label, sub_items in norm_rows:
        span_len = len(sub_items)
        start_r = cur_row
        for si, (keg_lbl, ur_txt) in enumerate(sub_items):
            r_obj = tbl.rows[cur_row]
            _row_flags(r_obj, cant_split=True, min_height_cm=0.9)
            if si == 0:
                _fill_cell(r_obj.cells[0], label, size_pt=9.5, align=WD_ALIGN_PARAGRAPH.CENTER, valign=WD_ALIGN_VERTICAL.CENTER, pad=(55, 55, 55, 55))
                _fill_cell(r_obj.cells[3], "", size_pt=9.5, align=WD_ALIGN_PARAGRAPH.CENTER, valign=WD_ALIGN_VERTICAL.CENTER)
            _fill_cell(r_obj.cells[1], keg_lbl, size_pt=9.5, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, valign=WD_ALIGN_VERTICAL.CENTER, pad=(55, 55, 70, 70))
            _fill_cell(r_obj.cells[2], ur_txt, size_pt=9.5, align=WD_ALIGN_PARAGRAPH.LEFT, valign=WD_ALIGN_VERTICAL.TOP, pad=(55, 55, 80, 80))
            cur_row += 1
        if span_len > 1:
            tbl.rows[start_r].cells[0].merge(tbl.rows[start_r + span_len - 1].cells[0])
            tbl.rows[start_r].cells[3].merge(tbl.rows[start_r + span_len - 1].cells[3])

    _set_table_fixed(tbl, [2.9, 2.7, 8.2, 2.8])

    # Small gap before framed Catatan + Mengetahui box matching Lampiran I (p38)
    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_before = Pt(4)
    p_sp.paragraph_format.space_after = Pt(4)

    box = doc.add_table(rows=2, cols=1)
    box.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(box, sz=4, color="000000")
    _row_flags(box.rows[0], cant_split=True, min_height_cm=1.75)
    c_cat = box.rows[0].cells[0]
    _cell_margins(c_cat, 70, 70, 95, 95)
    p1 = c_cat.paragraphs[0]
    p1.paragraph_format.space_before = Pt(0)
    p1.paragraph_format.space_after = Pt(14)
    _set_form_font(p1.add_run(f"Catatan  : {catatan_text}" if catatan_text else "Catatan  :"), size_pt=9.5)
    p2 = c_cat.add_paragraph()
    p2.paragraph_format.space_before = Pt(0)
    p2.paragraph_format.space_after = Pt(0)
    _set_form_font(p2.add_run("*dapat diisi permasalahan/kendala yang dialami dalam pelaksanaan Magang"), size_pt=9.0, italic=True)

    _row_flags(box.rows[1], cant_split=True, min_height_cm=3.0)
    c_sig = box.rows[1].cells[0]
    _cell_margins(c_sig, 90, 80, 95, 95)
    p_s1 = c_sig.paragraphs[0]
    p_s1.paragraph_format.left_indent = Cm(10.0)
    p_s1.paragraph_format.space_after = Pt(42)
    _set_form_font(p_s1.add_run(f"Mengetahui,\n{role_label}"), size_pt=10.0)
    p_s2 = c_sig.add_paragraph()
    p_s2.paragraph_format.left_indent = Cm(10.0)
    p_s2.paragraph_format.space_after = Pt(0)
    nip_part = f"\nNIP {pembimbing_nip}" if pembimbing_nip and not _is_unset(pembimbing_nip) else ""
    _set_form_font(p_s2.add_run(f"{pembimbing_name}{nip_part}"), size_pt=10.0)
    _set_table_fixed(box, [16.6])

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    _set_core_metadata(out_path, f"Lembar Konsultasi Magang ({role_label})", st["name"], ["Konsultasi", "Magang"])


def build_rpl_asesor(cfg: dict[str, Any], data_path: Path, catalog_path: Path, out_path: Path) -> None:
    """Lampiran C KEP-276/PKN/2025 - Lembar Penilaian RPL Pengalaman Kerja (Form Asesor)."""
    doc = _init_form_doc(margin_lr_cm=1.7, margin_tb_cm=1.1)
    st, mitra, sup = cfg["student"], cfg["mitra_magang"], cfg["supervisors"]
    inst = cfg.get("institution", {})
    catalog = _load_json(catalog_path)
    evidence = _load_json(data_path) if data_path.exists() else {}
    items, spans = _cpmk_scope_groups(catalog)
    items_by_id = {int(it["id"]): it for it in items}

    tbl = doc.add_table(rows=0, cols=6)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(tbl, sz=4, color="000000")

    asesor_name = (evidence.get("_asesor_name") if isinstance(evidence, dict) else None) or sup.get("dpm_name", "")
    asesor_nip = (evidence.get("_asesor_nip") if isinstance(evidence, dict) else None) or sup.get("dpm_nip", "")
    _add_assessment_identity_block(
        tbl,
        badge="Form Asesor",
        title="LEMBAR PENILAIAN RPL MAGANG BERBASIS PENGALAMAN KERJA",
        id_pairs=[
            ("Nama Mahasiswa", st["name"]),
            ("NIM", st["npm"]),
            ("Konsentrasi", st.get("konsentrasi", "-")),
            ("Kelas", st.get("kelas", "-")),
            ("Mitra Magang", f"{mitra['nama_instansi']}"),
            ("Nama DPM /Asesor RPL", asesor_name),
        ],
        total_cols=6,
    )

    # Header Row
    hdr = tbl.add_row()
    _row_flags(hdr, is_header=True, cant_split=True, min_height_cm=0.65)
    headers = [
        "No",
        "Indikator Penilaian Berdasarkan Capaian\nPembelajaran Mata Kuliah (CPMK) Magang",
        "Konsentrasi",
        "Bukti\nPendukung",
        "Nilai\n(Skala 0-100)",
        "Keterangan",
    ]
    for ci, ht in enumerate(headers):
        _fill_cell(hdr.cells[ci], ht, size_pt=8.0, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, pad=(30, 30, 45, 45))

    # 20 CPMK Rows + Exact Vertical Merges for Konsentrasi column
    row_map: dict[int, Any] = {}
    for cid in range(1, 21):
        it = items_by_id[cid]
        ev = evidence.get(str(cid), {}) if isinstance(evidence, dict) else {}
        bukti = "" if _is_unset(ev.get("bukti")) else str(ev.get("bukti", "")).strip()
        nilai = "" if _is_unset(str(ev.get("nilai") or ev.get("estimasi_skor") or "")) else str(ev.get("nilai") or ev.get("estimasi_skor") or "").strip()
        ket = str(ev.get("keterangan", "") or "").strip()

        r = tbl.add_row()
        _row_flags(r, cant_split=True, min_height_cm=0.38)
        row_map[cid] = r
        _fill_cell(r.cells[0], str(cid), size_pt=7.8, align=WD_ALIGN_PARAGRAPH.CENTER, line_spacing=1.05, pad=(18, 18, 35, 35))
        _fill_cell(r.cells[1], it["text"], size_pt=7.8, align=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.05, pad=(18, 18, 50, 50))
        _fill_cell(r.cells[3], bukti, size_pt=7.5, align=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.05, pad=(18, 18, 45, 45))
        _fill_cell(r.cells[4], nilai, size_pt=8.0, align=WD_ALIGN_PARAGRAPH.CENTER, line_spacing=1.05, pad=(18, 18, 35, 35))
        _fill_cell(r.cells[5], ket, size_pt=7.5, align=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.05, pad=(18, 18, 45, 45))

    for s_id, e_id, k_txt in spans:
        is_mand = "Mandatory" in k_txt
        _fill_cell(row_map[s_id].cells[2], k_txt, size_pt=7.5, italic=is_mand, align=WD_ALIGN_PARAGRAPH.CENTER, line_spacing=1.05, pad=(18, 18, 35, 35))
        if e_id > s_id:
            for cid_k in range(s_id, e_id):
                for cell in row_map[cid_k].cells:
                    for p in cell.paragraphs:
                        p.paragraph_format.keep_with_next = True
            row_map[s_id].cells[2].merge(row_map[e_id].cells[2])

    # Total Nilai row (col 5 solid black per p31)
    r_tot = tbl.add_row()
    _row_flags(r_tot, cant_split=True, min_height_cm=0.45)
    c_lbl = r_tot.cells[0]
    for ci in range(1, 4):
        c_lbl.merge(r_tot.cells[ci])
    _fill_cell(c_lbl, "Total Nilai", size_pt=8.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, pad=(20, 20, 45, 45))
    _fill_cell(r_tot.cells[4], "", size_pt=8.5, align=WD_ALIGN_PARAGRAPH.CENTER)
    _cell_shading(r_tot.cells[5], "000000")
    _fill_cell(r_tot.cells[5], "", size_pt=7.5)

    kota = inst.get("kota", "Tangsel")
    _add_assessment_signature_rows(
        tbl,
        total_cols=6,
        sign_col_start=4,
        date_line=f"{kota}, ......",
        role_line="DPM/Asesor RPL",
        signer_name=asesor_name,
        signer_nip=asesor_nip,
    )
    _set_table_fixed(tbl, [0.85, 6.55, 2.5, 3.0, 2.1, 2.6])

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    _set_core_metadata(out_path, "Lembar Penilaian RPL Magang I (Form Asesor)", st["name"], ["RPL", "Form Asesor"])


def build_penilaian_dpm(cfg: dict[str, Any], out_path: Path) -> None:
    """Lampiran D KEP-276/PKN/2025 - Lembar Penilaian Presentasi dan Laporan Magang (Form DPM)."""
    doc = _init_form_doc(margin_lr_cm=2.2, margin_tb_cm=2.0)
    st, mitra, sup = cfg["student"], cfg["mitra_magang"], cfg["supervisors"]
    inst = cfg.get("institution", {})

    tbl = doc.add_table(rows=0, cols=4)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(tbl, sz=4, color="000000")

    _add_assessment_identity_block(
        tbl,
        badge="Form DPM",
        title="LEMBAR PENILAIAN PRESENTASI DAN LAPORAN MAGANG",
        id_pairs=[
            ("Nama Mahasiswa", st["name"]),
            ("NIM", st["npm"]),
            ("Konsentrasi", st.get("konsentrasi", "-")),
            ("Kelas", st.get("kelas", "-")),
            ("Mitra Magang", f"{mitra['nama_instansi']}"),
            ("Nama DPM", sup["dpm_name"]),
        ],
        total_cols=4,
    )

    hdr = tbl.add_row()
    _row_flags(hdr, is_header=True, cant_split=True, min_height_cm=0.8)
    for ci, ht in enumerate(["No", "Indikator Penilaian", "Nilai (0-100)", "Keterangan"]):
        _fill_cell(hdr.cells[ci], ht, size_pt=9.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, pad=(55, 55, 70, 70))

    indicators = [
        ("1.", "Aktivitas (intensitas, sikap, dan perilaku) selama pembimbingan penyusunan laporan magang."),
        ("2.", "Kelengkapan dan kesesuaian format dengan ketentuan"),
        ("3.", "Teknik penulisan (kesesuaian dengan kaidah penulisan ilmiah)"),
        ("4.", "Ketajaman analisis pembahasan topik/masalah dengan usulan rekomendasi"),
        ("5.", "Kualitas paparan, presentasi, dan penggunaan bahasa lisan serta intonasi"),
    ]
    for no_txt, ind_txt in indicators:
        r = tbl.add_row()
        _row_flags(r, cant_split=True, min_height_cm=1.05)
        _fill_cell(r.cells[0], no_txt, size_pt=9.5, align=WD_ALIGN_PARAGRAPH.CENTER, pad=(55, 55, 60, 60))
        _fill_cell(r.cells[1], ind_txt, size_pt=9.5, align=WD_ALIGN_PARAGRAPH.LEFT, pad=(55, 55, 80, 80))
        _fill_cell(r.cells[2], "", size_pt=9.5, align=WD_ALIGN_PARAGRAPH.CENTER)
        _fill_cell(r.cells[3], "", size_pt=9.5, align=WD_ALIGN_PARAGRAPH.LEFT)

    r_tot = tbl.add_row()
    _row_flags(r_tot, cant_split=True, min_height_cm=0.65)
    r_tot.cells[0].merge(r_tot.cells[1])
    _fill_cell(r_tot.cells[0], "Total Nilai", size_pt=9.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    _fill_cell(r_tot.cells[2], "", size_pt=9.5, align=WD_ALIGN_PARAGRAPH.CENTER)
    _cell_shading(r_tot.cells[3], "000000")
    _fill_cell(r_tot.cells[3], "", size_pt=9.0)

    _add_assessment_signature_rows(
        tbl,
        total_cols=4,
        sign_col_start=2,
        date_line=f"{inst.get('kota', 'Tempat')}, ....",
        role_line="DPM",
        signer_name=sup["dpm_name"],
        signer_nip=sup.get("dpm_nip", ""),
    )
    _set_table_fixed(tbl, [1.2, 9.0, 3.1, 3.3])

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    _set_core_metadata(out_path, "Lembar Penilaian Presentasi dan Laporan Magang (Form DPM)", st["name"], ["Penilaian", "Form DPM"])


def build_penilaian_pl(cfg: dict[str, Any], catalog_path: Path, out_path: Path) -> None:
    """Lampiran E KEP-276/PKN/2025 - Lembar Penilaian Magang IDAKA (Form PL)."""
    doc = _init_form_doc(margin_lr_cm=1.7, margin_tb_cm=1.1)
    st, mitra, sup = cfg["student"], cfg["mitra_magang"], cfg["supervisors"]
    inst = cfg.get("institution", {})
    catalog = _load_json(catalog_path)
    items, spans = _cpmk_scope_groups(catalog)
    items_by_id = {int(it["id"]): it for it in items}

    # Page 1: Identity + Bagian A. Pelaksanaan Magang (70%) fitted onto 1 page matching p33
    tbl_a = doc.add_table(rows=0, cols=5)
    tbl_a.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(tbl_a, sz=4, color="000000")

    _add_assessment_identity_block(
        tbl_a,
        badge="Form PL",
        title="LEMBAR PENILAIAN MAGANG IDAKA",
        id_pairs=[
            ("Nama Mahasiswa", st["name"]),
            ("NIM", st["npm"]),
            ("Konsentrasi", st.get("konsentrasi", "-")),
            ("Kelas", st.get("kelas", "-")),
            ("Mitra Magang", f"{mitra['nama_instansi']}"),
            ("Nama PL", sup["pl_name"]),
        ],
        total_cols=5,
    )

    sec_a = tbl_a.add_row()
    _row_flags(sec_a, cant_split=True, min_height_cm=0.42)
    _fill_cell(sec_a.cells[0], "A.", size_pt=8.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, pad=(20, 20, 35, 35))
    sec_a.cells[1].merge(sec_a.cells[4])
    _fill_cell(sec_a.cells[1], "Pelaksanaan Magang (70%)", size_pt=8.5, bold=True, align=WD_ALIGN_PARAGRAPH.LEFT, pad=(20, 20, 55, 55))

    hdr_a = tbl_a.add_row()
    _row_flags(hdr_a, is_header=True, cant_split=True, min_height_cm=0.65)
    headers_a = [
        "No",
        "Indikator Penilaian Berdasarkan Capaian\nPembelajaran Mata Kuliah (CPMK) Magang",
        "Konsentrasi",
        "Nilai\n(Skala 0-100)",
        "Keterangan",
    ]
    for ci, ht in enumerate(headers_a):
        _fill_cell(hdr_a.cells[ci], ht, size_pt=8.0, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, pad=(25, 25, 45, 45))

    row_map: dict[int, Any] = {}
    for cid in range(1, 21):
        r = tbl_a.add_row()
        _row_flags(r, cant_split=True, min_height_cm=0.38)
        row_map[cid] = r
        _fill_cell(r.cells[0], str(cid), size_pt=8.0, align=WD_ALIGN_PARAGRAPH.CENTER, line_spacing=1.05, pad=(18, 18, 35, 35))
        _fill_cell(r.cells[1], items_by_id[cid]["text"], size_pt=8.0, align=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.05, pad=(18, 18, 55, 55))
        _fill_cell(r.cells[3], "", size_pt=8.0, align=WD_ALIGN_PARAGRAPH.CENTER, pad=(18, 18, 35, 35))
        _fill_cell(r.cells[4], "", size_pt=8.0, align=WD_ALIGN_PARAGRAPH.LEFT, pad=(18, 18, 45, 45))

    for s_id, e_id, k_txt in spans:
        _fill_cell(row_map[s_id].cells[2], k_txt, size_pt=7.5, italic=("Mandatory" in k_txt), align=WD_ALIGN_PARAGRAPH.CENTER, line_spacing=1.05, pad=(18, 18, 35, 35))
        if e_id > s_id:
            row_map[s_id].cells[2].merge(row_map[e_id].cells[2])

    tot_a = tbl_a.add_row()
    _row_flags(tot_a, cant_split=True, min_height_cm=0.45)
    tot_a.cells[0].merge(tot_a.cells[1])
    _fill_cell(tot_a.cells[0], "Total Nilai", size_pt=8.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, pad=(20, 20, 45, 45))
    _cell_shading(tot_a.cells[2], "000000")
    _fill_cell(tot_a.cells[2], "", size_pt=7.5)
    _fill_cell(tot_a.cells[3], "", size_pt=8.0, align=WD_ALIGN_PARAGRAPH.CENTER)
    _fill_cell(tot_a.cells[4], "", size_pt=8.0)
    _set_table_fixed(tbl_a, [0.85, 8.25, 3.1, 2.5, 2.9])

    # Page 2: Bagian B. Laporan dan Presentasi Magang (30%) + Signature block
    doc.add_page_break()
    tbl_b = doc.add_table(rows=0, cols=5)
    tbl_b.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(tbl_b, sz=4, color="000000")

    hdr_b = tbl_b.add_row()
    _row_flags(hdr_b, is_header=True, cant_split=True, min_height_cm=0.75)
    _fill_cell(hdr_b.cells[0], "B.", size_pt=9.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    _fill_cell(hdr_b.cells[1], "Laporan dan Presentasi Magang (30%)", size_pt=9.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    _cell_shading(hdr_b.cells[2], "000000")
    _fill_cell(hdr_b.cells[2], "", size_pt=8.5)
    _fill_cell(hdr_b.cells[3], "Nilai (0-100)", size_pt=9.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    _fill_cell(hdr_b.cells[4], "Keterangan", size_pt=9.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)

    ind_b = [
        ("1.", "Aktivitas (intensitas, sikap, dan perilaku) selama pembimbingan penyusunan laporan magang."),
        ("2.", "Kelengkapan dan kesesuaian format dengan ketentuan"),
        ("3.", "Teknik penulisan (kesesuaian dengan kaidah penulisan ilmiah)"),
        ("4.", "Ketajaman analisis pembahasan topik/masalah dengan usulan rekomendasi"),
        ("5.", "Kualitas paparan, presentasi, dan penggunaan bahasa lisan serta intonasi"),
    ]
    b_rows: list[Any] = []
    for no_txt, ind_txt in ind_b:
        r = tbl_b.add_row()
        _row_flags(r, cant_split=True, min_height_cm=0.95)
        b_rows.append(r)
        _fill_cell(r.cells[0], no_txt, size_pt=9.0, align=WD_ALIGN_PARAGRAPH.CENTER, pad=(45, 45, 50, 50))
        _fill_cell(r.cells[1], ind_txt, size_pt=9.0, align=WD_ALIGN_PARAGRAPH.LEFT, pad=(45, 45, 70, 70))
        _cell_shading(r.cells[2], "000000")
        _fill_cell(r.cells[2], "", size_pt=8.0)
        _fill_cell(r.cells[3], "", size_pt=9.0, align=WD_ALIGN_PARAGRAPH.CENTER)
        _fill_cell(r.cells[4], "", size_pt=9.0, align=WD_ALIGN_PARAGRAPH.LEFT)
    if len(b_rows) > 1:
        b_rows[0].cells[2].merge(b_rows[-1].cells[2])

    tot_b = tbl_b.add_row()
    _row_flags(tot_b, cant_split=True, min_height_cm=0.6)
    tot_b.cells[0].merge(tot_b.cells[1])
    _fill_cell(tot_b.cells[0], "Total Nilai", size_pt=9.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    _cell_shading(tot_b.cells[2], "000000")
    _fill_cell(tot_b.cells[2], "", size_pt=8.0)
    _fill_cell(tot_b.cells[3], "", size_pt=9.0, align=WD_ALIGN_PARAGRAPH.CENTER)
    _cell_shading(tot_b.cells[4], "000000")
    _fill_cell(tot_b.cells[4], "", size_pt=8.0)

    _add_assessment_signature_rows(
        tbl_b,
        total_cols=5,
        sign_col_start=3,
        date_line=f"{inst.get('kota', 'Tempat')}, ....",
        role_line="Pembimbing Lapangan",
        signer_name=sup["pl_name"],
        signer_nip=sup.get("pl_nip", ""),
    )
    _set_table_fixed(tbl_b, [0.85, 8.25, 3.1, 2.5, 2.9])

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    _set_core_metadata(out_path, "Lembar Penilaian Magang IDAKA (Form PL)", st["name"], ["Penilaian", "Form PL"])


def verify_form_docx(docx_path: Path, expected_markers: list[str], expected_author: str) -> None:
    doc = Document(str(docx_path))
    text_parts = [p.text for p in doc.paragraphs]
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                text_parts.append(cell.text)
                for stbl in cell.tables:
                    for sr in stbl.rows:
                        for sc in sr.cells:
                            text_parts.append(sc.text)
    blob = "\n".join(text_parts)
    for mk in expected_markers:
        assert mk in blob, f"{docx_path.name}: missing expected text '{mk}'"
    assert (doc.core_properties.author or "").strip() == expected_author.strip(), (
        f"{docx_path.name}: author mismatch {doc.core_properties.author!r} != {expected_author!r}"
    )
    print(f"[PASS] Verified form -> {docx_path.name} (tables={len(doc.tables)}, author={doc.core_properties.author!r})")


def main() -> int:
    parser = argparse.ArgumentParser(description="Build all official KEP-276/PKN/2025 Magang forms (.docx)")
    parser.add_argument("--config", type=Path, default=Path("magang_config.json"))
    parser.add_argument(
        "--form",
        choices=("peminatan", "logbook", "konsultasi", "rpl", "penilaian_dpm", "penilaian_pl", "all"),
        required=True,
    )
    parser.add_argument("--data-dir", type=Path, default=Path("02. Logbook & Konsultasi"))
    parser.add_argument("--output-dir", type=Path, default=Path("04. Output"))
    parser.add_argument("--force", action="store_true", help="Overwrite existing manually edited or untracked form DOCX files after user confirmation")
    args = parser.parse_args()

    scripts_dir = str(Path(__file__).resolve().parent)
    if scripts_dir not in sys.path:
        sys.path.insert(0, scripts_dir)
    from output_guard import check_overwrite_allowed, record_output

    ws_root = args.config.resolve().parent if args.config.exists() else Path(__file__).resolve().parent.parent
    planned_outputs: list[Path] = []
    if args.form in ("peminatan", "all"):
        planned_outputs.append(args.output_dir / "Formulir_Peminatan_Magang.docx")
    if args.form in ("logbook", "all"):
        planned_outputs.append(args.output_dir / "Logbook_Magang.docx")
    if args.form in ("konsultasi", "all"):
        planned_outputs.append(args.output_dir / "Lembar_Konsultasi_DPM.docx")
        planned_outputs.append(args.output_dir / "Lembar_Konsultasi_PL.docx")
    if args.form in ("rpl", "all"):
        planned_outputs.append(args.output_dir / "Lembar_Penilaian_RPL_Asesor.docx")
    if args.form in ("penilaian_dpm", "all"):
        planned_outputs.append(args.output_dir / "Lembar_Penilaian_DPM.docx")
    if args.form in ("penilaian_pl", "all"):
        planned_outputs.append(args.output_dir / "Lembar_Penilaian_PL.docx")
    for p in planned_outputs:
        check_overwrite_allowed(p, workspace_root=ws_root, force=args.force)

    cfg = _load_json(args.config)
    catalog_path = Path(__file__).resolve().parent / "cpmk_catalog.json"
    st_name = cfg["student"]["name"]
    built_checks: list[tuple[Path, list[str]]] = []

    if args.form in ("peminatan", "all"):
        out = args.output_dir / "Formulir_Peminatan_Magang.docx"
        build_peminatan(cfg, args.data_dir / "peminatan.json", out)
        built_checks.append((out, ["FORMULIR PEMINATAN MAGANG", "Alternatif 1", "Alternatif 2", "NIM"]))

    if args.form in ("logbook", "all"):
        out = args.output_dir / "Logbook_Magang.docx"
        build_logbook(cfg, args.data_dir / "logbook.json", out)
        built_checks.append((out, ["LOGBOOK AKTIVITAS MAGANG MAHASISWA", "No", "Tanggal", "Hadir", "Uraian Kegiatan", "Output/Hasil", "Paraf"]))

    if args.form in ("konsultasi", "all"):
        sup = cfg["supervisors"]
        out_dpm = args.output_dir / "Lembar_Konsultasi_DPM.docx"
        build_konsultasi(cfg, args.data_dir / "konsultasi_dpm.json", out_dpm, "Dosen Pembimbing Magang", sup["dpm_name"], sup.get("dpm_nip", ""))
        built_checks.append((out_dpm, ["LEMBAR KONSULTASI MAGANG (DOSEN PEMBIMBING MAGANG)", "Pertemuan Ke-/", "Catatan", "Dosen Pembimbing Magang"]))

        out_pl = args.output_dir / "Lembar_Konsultasi_PL.docx"
        build_konsultasi(cfg, args.data_dir / "konsultasi_pl.json", out_pl, "Pembimbing Lapangan", sup["pl_name"], sup.get("pl_nip", ""))
        built_checks.append((out_pl, ["LEMBAR KONSULTASI MAGANG (PEMBIMBING LAPANGAN)", "Pertemuan Ke-/", "Catatan", "Pembimbing Lapangan"]))

    if args.form in ("rpl", "all"):
        out_rpl = args.output_dir / "Lembar_Penilaian_RPL_Asesor.docx"
        build_rpl_asesor(cfg, args.data_dir / "rpl_evidence.json", catalog_path, out_rpl)
        built_checks.append((out_rpl, ["Form Asesor", "LEMBAR PENILAIAN RPL MAGANG BERBASIS PENGALAMAN KERJA", "Total Nilai"]))

    if args.form in ("penilaian_dpm", "all"):
        out_pdpm = args.output_dir / "Lembar_Penilaian_DPM.docx"
        build_penilaian_dpm(cfg, out_pdpm)
        built_checks.append((out_pdpm, ["Form DPM", "LEMBAR PENILAIAN PRESENTASI DAN LAPORAN MAGANG", "Total Nilai"]))

    if args.form in ("penilaian_pl", "all"):
        out_ppl = args.output_dir / "Lembar_Penilaian_PL.docx"
        build_penilaian_pl(cfg, catalog_path, out_ppl)
        built_checks.append((out_ppl, ["Form PL", "LEMBAR PENILAIAN MAGANG IDAKA", "Pelaksanaan Magang (70%)", "Laporan dan Presentasi Magang (30%)"]))

    for path, markers in built_checks:
        verify_form_docx(path, markers, st_name)
        record_output(path, workspace_root=ws_root, generator=f"build_forms_docx.py:{args.form}")

    print(f"FORMS_BUILT: {args.form} ({len(built_checks)} files) -> {args.output_dir.resolve()}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
