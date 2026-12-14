#!/usr/bin/env python3
"""Build 100% editable, editorial-grade Presentation (.pptx) for PKN STAN Magang evaluation
using scripts/pptx_kit.py. Enforces open-canvas editorial hierarchy (zero AI box-spam),
legible >=11.5pt body typography, 300 DPI charts, and Track 1/2/3 design parity.
"""
from __future__ import annotations

import argparse
import json
import pathlib
import sys
from typing import Any

from pptx import Presentation
from pptx.enum.text import PP_ALIGN

SCRIPTS_DIR = pathlib.Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from pptx_kit import (  # noqa: E402
    ThemeTokens,
    add_arrow_down,
    add_arrow_right,
    add_badge,
    add_chrome,
    add_circle_num,
    add_closing_slide,
    add_cover_slide,
    add_dark_card,
    add_kpi_stack,
    add_picture_fit,
    add_rect,
    add_styled_table,
    add_textbox,
    add_tint_band,
    load_theme_from_config,
)


def _resolve_asset(raw: str | None, base_dir: pathlib.Path | None) -> pathlib.Path | None:
    if not raw:
        return None
    p = pathlib.Path(raw)
    if p.is_absolute():
        return p
    if base_dir is not None and (base_dir / p).exists():
        return base_dir / p
    kit_rel = SCRIPTS_DIR.parent / p
    return kit_rel if kit_rel.exists() else p


def _split_title_lines(title: str, max_chars: int = 38) -> list[str]:
    words = title.split()
    lines: list[str] = []
    cur: list[str] = []
    for w in words:
        cand = " ".join(cur + [w])
        if len(cand) > max_chars and cur:
            lines.append(" ".join(cur))
            cur = [w]
        else:
            cur.append(w)
    if cur:
        lines.append(" ".join(cur))
    return lines[:4]


def _render_left_narrative(slide, theme: ThemeTokens, spec: dict[str, Any], base_dir: pathlib.Path | None) -> None:
    """Open white-canvas narrative points with thin left accent bars + right visual + optional bottom tint band."""
    items = spec.get("items", [])[:4]
    img_p = _resolve_asset(spec.get("image"), base_dir)
    has_img = bool(img_p and img_p.exists())
    has_bottom = bool(spec.get("bottom_box"))
    avail_h = 4.05 if has_bottom else 5.05
    left_w = 7.45 if has_img else (theme.slide_w_in - 0.90)
    n = max(len(items), 1)
    row_h = avail_h / n
    accents = [theme.primary, theme.secondary, theme.accent_dark, theme.positive]

    for idx, it in enumerate(items):
        iy = 1.34 + idx * row_h
        stripe_h = max(0.75, row_h - 0.20)
        add_rect(slide, 0.45, iy + 0.04, 0.05, stripe_h, fill_color=accents[idx % len(accents)])
        add_textbox(
            slide,
            0.62,
            iy,
            left_w - 0.20,
            0.30,
            it.get("heading", ""),
            size=13.0,
            color=theme.primary,
            font_name=theme.font_head,
            bold=True,
            margin_lr=0.0,
            margin_tb=0.0,
            role="heading",
        )
        add_textbox(
            slide,
            0.62,
            iy + 0.30,
            left_w - 0.20,
            stripe_h - 0.26,
            it.get("bullets", []),
            size=11.5,
            color=theme.slate,
            font_name=theme.font_body,
            line_spacing=1.22,
            space_after=4,
            bold_color=theme.primary,
            sup_color=theme.secondary,
            margin_lr=0.0,
            margin_tb=0.0,
            role="body",
        )

    if has_img and img_p is not None:
        add_picture_fit(slide, img_p, 8.15, 1.38, theme.slide_w_in - 8.60, avail_h - 0.30, auto_trim=True)
        if spec.get("image_caption"):
            add_textbox(
                slide,
                8.15,
                1.38 + avail_h - 0.28,
                theme.slide_w_in - 8.60,
                0.30,
                spec["image_caption"],
                size=10.0,
                color=theme.muted,
                font_name=theme.font_body,
                align=PP_ALIGN.CENTER,
                margin_lr=0.0,
                role="caption",
            )

    if has_bottom:
        bb = spec["bottom_box"]
        by = 5.48
        add_tint_band(slide, 0.45, by, theme.slide_w_in - 0.90, 1.00, fill_color=theme.accent_soft, accent_color=theme.accent_dark)
        add_textbox(slide, 0.70, by + 0.10, theme.slide_w_in - 1.40, 0.26, bb.get("heading", "Sorotan Utama:"), size=12.0, color=theme.primary, font_name=theme.font_head, bold=True, margin_lr=0.0, margin_tb=0.0, role="heading")
        add_textbox(slide, 0.70, by + 0.38, theme.slide_w_in - 1.40, 0.56, bb.get("text", ""), size=11.5, color=theme.ink, font_name=theme.font_body, line_spacing=1.20, bold_color=theme.primary, margin_lr=0.0, margin_tb=0.0, role="body")


def _render_dark_left_items(slide, theme: ThemeTokens, spec: dict[str, Any]) -> None:
    """Left solid dark contrast anchor card + right open white hairline-separated badge rows."""
    left_card = spec.get("left_card", {})
    add_dark_card(
        slide,
        0.45,
        1.36,
        4.45,
        5.08,
        left_card.get("heading", "SOROTAN UTAMA"),
        left_card.get("bullets", []),
        theme=theme,
        title_size=13.5,
        body_size=11.5,
    )
    rows = spec.get("right_rows", [])[:4]
    n = max(len(rows), 1)
    rx = 5.20
    rw = theme.slide_w_in - rx - 0.45
    row_h = 5.08 / n
    for idx, row in enumerate(rows):
        ry = 1.36 + idx * row_h
        if idx > 0:
            add_rect(slide, rx, ry - 0.06, rw, 0.015, fill_color=theme.border_light)
        badge_fill = theme.primary if idx % 2 == 0 else theme.accent
        badge_txt = theme.white if idx % 2 == 0 else theme.primary
        add_badge(slide, rx, ry + 0.04, 0.92, 0.34, row.get("tag", f"{idx + 1}"), fill_color=badge_fill, text_color=badge_txt, font_size=10.0, font_name=theme.font_head)
        add_textbox(slide, rx + 1.08, ry + 0.02, rw - 1.08, 0.48, row.get("title", ""), size=12.5, color=theme.primary, font_name=theme.font_head, bold=True, line_spacing=1.18, margin_lr=0.0, margin_tb=0.0, role="heading")
        add_textbox(slide, rx + 1.08, ry + 0.52, rw - 1.08, row_h - 0.60, row.get("desc", ""), size=11.5, color=theme.slate, font_name=theme.font_body, line_spacing=1.20, bold_color=theme.primary, sup_color=theme.secondary, margin_lr=0.0, margin_tb=0.0, role="body")


def _render_circles_2col(slide, theme: ThemeTokens, spec: dict[str, Any], base_dir: pathlib.Path | None) -> None:
    """Open 2-column numbered circle points separated by a thin vertical divider."""
    items = spec.get("items", [])[:8]
    mid = (len(items) + 1) // 2
    left_items = items[:mid]
    right_items = items[mid:]
    col_w = 5.95
    add_rect(slide, 6.66, 1.38, 0.015, 5.02, fill_color=theme.border_light)

    for col_idx, col_list in enumerate((left_items, right_items)):
        cx = 0.45 if col_idx == 0 else 6.92
        n_col = max(len(col_list), 1)
        slot_h = 5.02 / max(n_col, 3)
        for i, it in enumerate(col_list):
            num = it.get("num", (i + 1) if col_idx == 0 else (mid + i + 1))
            iy = 1.40 + i * slot_h
            add_circle_num(slide, cx + 0.20, iy + 0.20, 0.19, num, fill_color=theme.primary if col_idx == 0 else theme.secondary, text_color=theme.white, font_size=11.0, font_name=theme.font_head)
            add_textbox(slide, cx + 0.52, iy + 0.02, col_w - 0.52, 0.28, it.get("heading", ""), size=13.0, color=theme.primary, font_name=theme.font_head, bold=True, margin_lr=0.0, margin_tb=0.0, role="heading")
            add_textbox(slide, cx + 0.52, iy + 0.32, col_w - 0.52, slot_h - 0.36, it.get("desc", ""), size=11.5, color=theme.slate, font_name=theme.font_body, line_spacing=1.20, bold_color=theme.primary, sup_color=theme.secondary, margin_lr=0.0, margin_tb=0.0, role="body")

    img_p = _resolve_asset(spec.get("image"), base_dir)
    if img_p and img_p.exists() and len(right_items) <= 2:
        add_picture_fit(slide, img_p, 7.15, 4.35, 5.45, 2.05, auto_trim=True)


def _render_grid_2x2(slide, theme: ThemeTokens, spec: dict[str, Any]) -> None:
    """Clean 2x2 top-ruled semantic quadrants + optional bottom position band."""
    cards = spec.get("cards", [])[:4]
    has_bot = bool(spec.get("bottom_box"))
    grid_h = 3.82 if has_bot else 5.02
    row_h = (grid_h - 0.20) / 2
    col_w = (theme.slide_w_in - 0.90 - 0.28) / 2
    accents = [theme.primary, theme.secondary, theme.positive, theme.warning]

    for idx, c in enumerate(cards):
        r, col = divmod(idx, 2)
        cx = 0.45 + col * (col_w + 0.28)
        cy = 1.36 + r * (row_h + 0.20)
        add_rect(slide, cx, cy, col_w, row_h, fill_color=theme.surface_soft, rounded=theme.rounded_cards)
        add_rect(slide, cx, cy, col_w, 0.05, fill_color=accents[idx % 4])
        add_textbox(slide, cx + 0.16, cy + 0.10, col_w - 0.32, 0.30, c.get("heading", ""), size=12.5, color=theme.primary, font_name=theme.font_head, bold=True, margin_lr=0.0, margin_tb=0.0, role="heading")
        add_textbox(slide, cx + 0.16, cy + 0.42, col_w - 0.32, row_h - 0.48, c.get("bullets", []), size=11.0, color=theme.slate, font_name=theme.font_body, line_spacing=1.18, space_after=4, bold_color=theme.primary, sup_color=theme.secondary, margin_lr=0.0, margin_tb=0.0, role="card")

    if has_bot:
        bb = spec["bottom_box"]
        by = 5.34
        add_tint_band(slide, 0.45, by, theme.slide_w_in - 0.90, 1.12, fill_color=theme.row_alt, accent_color=theme.primary)
        add_textbox(slide, 0.68, by + 0.08, theme.slide_w_in - 1.36, 0.26, bb.get("heading", ""), size=11.5, color=theme.primary, font_name=theme.font_head, bold=True, margin_lr=0.0, margin_tb=0.0, role="heading")
        add_textbox(slide, 0.68, by + 0.34, theme.slide_w_in - 1.36, 0.72, bb.get("bullets", bb.get("text", "")), size=11.0, color=theme.ink, font_name=theme.font_body, line_spacing=1.18, bold_color=theme.primary, margin_lr=0.0, margin_tb=0.0, role="body")


def _render_layered_flow(slide, theme: ThemeTokens, spec: dict[str, Any]) -> None:
    """Multi-tier layered vector diagram (1 top -> arrows -> 2 mid -> arrows -> 3 bottom), zero identical boxes."""
    top_box = spec.get("top")
    mid_boxes = spec.get("mid", [])[:2]
    bot_boxes = spec.get("bottom", [])[:3]
    total_w = theme.slide_w_in - 0.90

    if top_box:
        add_tint_band(slide, 0.45, 1.34, total_w, 0.98, fill_color=theme.surface_soft, accent_color=theme.accent_dark)
        add_textbox(slide, 0.68, 1.42, total_w - 0.40, 0.26, top_box.get("title", ""), size=12.0, color=theme.primary, font_name=theme.font_head, bold=True, margin_lr=0.0, margin_tb=0.0, role="heading")
        add_textbox(slide, 0.68, 1.70, total_w - 0.40, 0.56, top_box.get("desc", ""), size=11.0, color=theme.slate, font_name=theme.font_body, line_spacing=1.18, bold_color=theme.primary, sup_color=theme.secondary, margin_lr=0.0, margin_tb=0.0, role="body")

    if mid_boxes:
        mw = (total_w - 0.30) / len(mid_boxes)
        for i, mb in enumerate(mid_boxes):
            mx = 0.45 + i * (mw + 0.30)
            if top_box:
                add_arrow_down(slide, mx + mw / 2, 2.38, h=0.22, color=theme.primary)
            add_rect(slide, mx, 2.64, mw, 1.48, fill_color=theme.surface_soft, rounded=theme.rounded_cards)
            add_rect(slide, mx, 2.64, mw, 0.06, fill_color=theme.primary if i == 0 else theme.secondary)
            add_textbox(slide, mx + 0.16, 2.74, mw - 0.32, 0.28, mb.get("title", ""), size=12.0, color=theme.primary, font_name=theme.font_head, bold=True, margin_lr=0.0, margin_tb=0.0, role="heading")
            add_textbox(slide, mx + 0.16, 3.04, mw - 0.32, 1.02, mb.get("bullets", mb.get("desc", "")), size=11.0, color=theme.slate, font_name=theme.font_body, line_spacing=1.18, space_after=4, bold_color=theme.primary, sup_color=theme.secondary, margin_lr=0.0, margin_tb=0.0, role="card")

    if bot_boxes:
        add_arrow_down(slide, 0.45 + total_w / 2, 4.18, h=0.20, color=theme.primary)
        nb = len(bot_boxes)
        aw = 0.24
        bw = (total_w - aw * (nb - 1)) / nb
        for i, bb in enumerate(bot_boxes):
            bx = 0.45 + i * (bw + aw)
            is_dark = bool(bb.get("dark", i == nb - 1))
            if is_dark:
                add_dark_card(slide, bx, 4.44, bw, 2.02, bb.get("title", ""), bb.get("bullets", []), theme=theme, title_size=12.0, body_size=11.0)
            else:
                add_rect(slide, bx, 4.44, bw, 2.02, fill_color=theme.accent_soft if i == 1 else theme.surface_soft, rounded=theme.rounded_cards)
                add_rect(slide, bx, 4.44, 0.05, 2.02, fill_color=theme.accent_dark if i == 1 else theme.primary)
                add_textbox(slide, bx + 0.16, 4.54, bw - 0.30, 0.28, bb.get("title", ""), size=12.0, color=theme.primary, font_name=theme.font_head, bold=True, margin_lr=0.0, margin_tb=0.0, role="heading")
                add_textbox(slide, bx + 0.16, 4.86, bw - 0.30, 1.50, bb.get("bullets", []), size=11.0, color=theme.ink, font_name=theme.font_body, line_spacing=1.18, space_after=4, bold_color=theme.primary, sup_color=theme.secondary, margin_lr=0.0, margin_tb=0.0, role="card")
            if i < nb - 1:
                add_arrow_right(slide, bx + bw + 0.02, 5.45, w=aw - 0.04, color=theme.primary)


def _render_chart_kpi(slide, theme: ThemeTokens, spec: dict[str, Any], base_dir: pathlib.Path | None) -> None:
    """Direct-on-canvas Matplotlib chart(s) (no heavy border box!) + hairline KPI stack."""
    imgs_raw = spec.get("images") or ([spec["image"]] if spec.get("image") else [])
    imgs = [p for raw in imgs_raw if (p := _resolve_asset(raw, base_dir)) and p.exists()]
    kpis_raw = spec.get("kpis") or []
    has_note = bool(spec.get("chart_note"))
    chart_h = 4.35 if has_note else 5.05

    if len(imgs) >= 2:
        add_picture_fit(slide, imgs[0], 0.45, 1.40, 3.80, chart_h, auto_trim=True)
        add_picture_fit(slide, imgs[1], 4.38, 1.40, 3.90, chart_h, auto_trim=True)
    elif len(imgs) == 1:
        add_picture_fit(slide, imgs[0], 0.45, 1.38, 7.80, chart_h, auto_trim=True)

    if has_note:
        add_textbox(slide, 0.45, 5.88, 7.85, 0.56, spec["chart_note"], size=11.0, color=theme.slate, font_name=theme.font_body, line_spacing=1.18, bold_color=theme.primary, sup_color=theme.secondary, margin_lr=0.0, role="body")

    kpis = [(k.get("label", ""), k.get("value", ""), k.get("desc", ""), k.get("color")) for k in kpis_raw[:3]]
    if kpis:
        add_kpi_stack(slide, 8.55, 1.40, theme.slide_w_in - 9.00, kpis, theme=theme, row_gap=1.68)


def _render_table_slide(slide, theme: ThemeTokens, spec: dict[str, Any]) -> None:
    headers = spec.get("headers", [])
    rows = spec.get("rows", [])
    total_w = theme.slide_w_in - 0.90
    col_widths = spec.get("col_widths") or ([round(total_w / max(len(headers), 1), 3)] * len(headers))
    center_cols = set(spec.get("center_cols", []))
    row_h_hdr = float(spec.get("row_height_header", 0.50))
    row_h_body = float(spec.get("row_height_body", min(0.64, 3.70 / max(len(rows), 1))))
    tbl_h = row_h_hdr + len(rows) * row_h_body
    add_styled_table(
        slide,
        0.45,
        1.38,
        col_widths,
        row_h_hdr,
        row_h_body,
        headers=headers,
        rows=rows,
        theme=theme,
        font_size=float(spec.get("table_font_pt", 10.5)),
        center_cols=center_cols,
    )
    if spec.get("bottom_note"):
        by = max(1.56 + tbl_h, 5.66)
        add_rect(slide, 0.45, by, 0.05, 0.72, fill_color=theme.accent_dark)
        add_textbox(slide, 0.64, by + 0.02, total_w - 0.25, 0.72, spec["bottom_note"], size=11.5, color=theme.slate, font_name=theme.font_body, line_spacing=1.20, bold_color=theme.primary, sup_color=theme.secondary, margin_lr=0.0, role="body")


def _default_slides_spec(cfg: dict[str, Any]) -> list[dict[str, Any]]:
    st, mitra, sup = cfg["student"], cfg["mitra_magang"], cfg["supervisors"]
    cpmk_count = len(cfg.get("report", {}).get("selected_cpmk_ids", []))
    return [
        {
            "layout": "left_narrative",
            "section": "BAB I • PENDAHULUAN",
            "title": "Latar Belakang dan Urgensi Kajian",
            "takeaway": f"Identifikasi isu utama di {mitra['unit_divisi']} menjadi landasan penugasan dan analisis ilmiah.",
            "items": [
                {"heading": "1. Konteks Operasional Unit", "bullets": [cfg["report"].get("topic_summary", "Uraian isu nyata pada unit mitra magang."), f"Pelaksanaan bertempat di {mitra['nama_instansi']} ({mitra['unit_divisi']})."]},
                {"heading": "2. Kerangka Regulasi & Standar", "bullets": ["Menelaah kesesuaian praktik lapangan terhadap regulasi resmi dan standar akuntabilitas.", "Menilai celah antara prosedur formal dan pelaksanaan teknis."]},
                {"heading": "3. Fokus Kontribusi Kajian", "bullets": ["Menyajikan bukti lapangan bebas data rahasia wajib pajak/klien.", "Merumuskan rekomendasi operasional dan memenuhi syarat minimal 75% CPMK."]},
            ],
            "bottom_box": {"heading": "Pertanyaan Utama Evaluasi:", "text": f"Bagaimana perbaikan tata kelola pada {mitra['unit_divisi']} dapat memperkuat efektivitas kinerja unit?"},
            "sources": ["[1] Pedoman Magang PKN STAN KEP-276/PKN/2025."],
            "notes": f"Bapak/Ibu pembimbing, pada Bab I dijelaskan alasan substantif pemilihan topik magang di {mitra['unit_divisi']}.",
        },
        {
            "layout": "dark_left_items",
            "section": "BAB I • TUJUAN & MANFAAT",
            "title": "Tujuan Penulisan dan Keterkaitan CPMK",
            "takeaway": "Setiap tujuan operasional ditautkan langsung kepada pemenuhan Capaian Pembelajaran Mata Kuliah (CPMK).",
            "left_card": {
                "heading": "MANFAAT KAJIAN (BAB 1.3)",
                "bullets": [
                    "**Bagi Mahasiswa:** Mengasah analisis regulasi, pengolahan data riil, serta etika profesi.",
                    "**Bagi PKN STAN:** Memperkuat kurikulum berbasis praktik terkini di instansi mitra.",
                    "**Bagi Mitra Magang:** Menghasilkan masukan terukur yang siap ditindaklanjuti unit.",
                ],
            },
            "right_rows": [
                {"tag": "TUJUAN 1", "title": "Menelaah ketentuan regulasi dan proses bisnis unit (CPMK 7)", "desc": "Mengevaluasi mandat kelembagaan serta alur kerja sesuai aturan berlaku."},
                {"tag": "TUJUAN 2", "title": "Menguji kondisi empiris dan ketepatan data lapangan (CPMK 13, 19)", "desc": "Mengolah data operasional secara bersih tanpa kebocoran data rahasia."},
                {"tag": "TUJUAN 3", "title": "Menghasilkan rekomendasi berbasis manajemen risiko (CPMK 8, Wajib Prodi)", "desc": f"Memenuhi total {cpmk_count} dari 20 CPMK termasuk seluruh CPMK wajib."},
            ],
            "sources": ["[1] KEP-276/PKN/2025 dan Laporan Magang Bab I."],
            "notes": "Setiap tujuan di Subbab 1.2 dipetakan eksplisit ke CPMK terkait beserta manfaatnya bagi mahasiswa, kampus, dan mitra.",
        },
        {
            "layout": "layered_flow",
            "section": "BAB II • PELAKSANAAN MAGANG",
            "title": "Alur Kerja dan Pemenuhan Kompetensi Magang",
            "takeaway": f"Kegiatan berjalan bertahap pada {mitra['tanggal_mulai']} s.d. {mitra['tanggal_selesai']} dengan pemenuhan {cpmk_count}/20 CPMK.",
            "top": {"title": "1. Orientasi Kelembagaan & Mandat Unit", "desc": f"Pemahaman struktur organisasi, tupoksi, dan regulasi pada {mitra['unit_divisi']}."},
            "mid": [
                {"title": "2A. Pengumpulan & Pembersihan Data", "bullets": ["Kompilasi bahan kerja harian, kertas kerja, dan data publik pendukung.", "Verifikasi duplikasi dan konsistensi klasifikasi."]},
                {"title": "2B. Telaah Literatur & Regulasi", "bullets": ["Sintesis aturan perundang-undangan dan artikel ilmiah terindeks.", "Menjamin analisis terbebas dari bias deskriptif."]},
            ],
            "bottom": [
                {"title": "3. Evaluasi Kesenjangan", "bullets": ["Uji kondisi aktual terhadap standar.", "Identifikasi akar masalah."]},
                {"title": "4. Menjaga Etika & PII", "bullets": ["Agregasi penuh sesuai aturan.", "Memenuhi CPMK 8 wajib."]},
                {"title": "5. Rekomendasi & Laporan", "bullets": ["Menjawab seluruh tujuan Bab I.", "Siap evaluasi DPM & PL."], "dark": True},
            ],
            "sources": ["[1] Logbook Mahasiswa dan Matriks Pemetaan CPMK."],
            "notes": "Diagram alur ini merangkum tahapan kerja nyata dari orientasi hingga pelaporan akhir.",
        },
        {
            "layout": "grid_2x2",
            "section": "BAB III • PEMBAHASAN",
            "title": "Kerangka Teori, Temuan Empiris, dan Arah Rekomendasi",
            "takeaway": "Analisis menghubungkan kerangka konseptual, fakta lapangan, keterkaitan CPMK, serta langkah perbaikan konkret.",
            "cards": [
                {"heading": "1. Landasan Teori & Regulasi (Bab 3.1)", "bullets": ["• Mengacu pada peraturan pengelola keuangan publik serta standar operasional mitra.", "• Didukung literatur ilmiah peer-reviewed terkini."]},
                {"heading": "2. Profil Kasus Lapangan (Bab 3.2)", "bullets": ["• Mengurai temuan empiris dari bahan kerja dan data agregat unit.", "• Menampilkan komparasi kuantitatif dalam tabel dan grafik."]},
                {"heading": "3. Analisis Kesenjangan & CPMK (Bab 3.3)", "bullets": ["• Membandingkan praktik eksisting dengan prinsip efektivitas dan risiko.", "• Mengaitkan temuan langsung dengan CPMK wajib dan konsentrasi."]},
                {"heading": "4. Rekomendasi Terukur (Bab 3.3)", "bullets": ["• Langkah perbaikan operasional yang realistis diterapkan mitra.", "• Penguatan tata kelola data dan koordinasi antarunit."]},
            ],
            "bottom_box": {"heading": "Komitmen Pelaporan Bebas PII:", "text": "Seluruh data dan temuan dalam paparan ini disajikan secara agregat tanpa membuka identitas pribadi wajib pajak atau klien."},
            "sources": ["[1] Bab III Pembahasan Laporan Magang."],
            "notes": "Pada Bab III, teori dan temuan lapangan dipertemukan untuk menyusun rekomendasi yang realistis.",
        },
        {
            "layout": "closing",
            "section": "BAB IV • PENUTUP",
            "title": "Simpulan & Kesediaan Diskusi",
            "heading_lines": ["Terima Kasih &", "Siap Berdiskusi"],
            "summary": [
                ("1. Tujuan Kajian Terjawab Tuntas", "Seluruh simpulan Bab IV selaras 1-to-1 dengan rumusan tujuan pada Bab I."),
                ("2. Rekomendasi Aplikatif bagi Mitra", "Masukan perbaikan disusun spesifik untuk unit penempatan dan mudah ditindaklanjuti."),
                (f"3. Kepatuhan {cpmk_count}/20 CPMK & KEP-276", "Laporan, Logbook, dan Lembar Konsultasi telah memenuhi pedoman resmi PKN STAN."),
            ],
            "contact": [f"**{st['name']}**  ·  NPM {st['npm']}  ·  {st['program_studi']}", f"DPM: {sup['dpm_name']}   •   PL: {sup['pl_name']}"],
            "notes": "Demikian paparan singkat Laporan Magang. Penulis memohon arahan dan pertanyaan dari Bapak/Ibu pembimbing.",
        },
    ]


def build_pptx(
    cfg: dict[str, Any],
    slides_spec: list[dict[str, Any]] | None,
    out_path: pathlib.Path,
    theme: ThemeTokens,
    base_dir: pathlib.Path | None = None,
    mode: str = "laporan",
) -> None:
    prs = Presentation()
    prs.slide_width = int(round(theme.slide_w_in * 914400))
    prs.slide_height = int(round(theme.slide_h_in * 914400))

    st, inst, mitra, sup = cfg["student"], cfg["institution"], cfg["mitra_magang"], cfg["supervisors"]
    spec_list = slides_spec if slides_spec else _default_slides_spec(cfg)

    has_custom_cover = bool(spec_list and spec_list[0].get("layout") == "cover")
    total_slides = len(spec_list) + (0 if has_custom_cover else 1)

    badge_default = "PAPARAN PROPOSAL MAGANG" if mode == "proposal" else "PAPARAN LAPORAN MAGANG"
    if has_custom_cover:
        cov = spec_list[0]
        hero_p = _resolve_asset(cov.get("image"), base_dir)
        add_cover_slide(
            prs,
            theme,
            badge_text=cov.get("badge", badge_default),
            institution_title=inst.get("kampus", "POLITEKNIK KEUANGAN NEGARA STAN"),
            program_subtitle=f"{st['program_studi']}  ·  Konsentrasi {st.get('konsentrasi', '-')}",
            deck_title_lines=cov.get("title_lines") or _split_title_lines(cfg["report"]["title"]),
            metadata_lines=cov.get("metadata")
            or [
                f"**Penyusun:** {st['name']} (NPM {st['npm']})",
                f"**Mitra Magang:** {mitra['nama_instansi']} ({mitra['unit_divisi']})",
                f"**DPM:** {sup['dpm_name']}   ·   **PL:** {sup['pl_name']}",
            ],
            page_label=f"Slide 1 / {total_slides}",
            hero_img_path=hero_p,
            hero_caption_lines=cov.get("hero_caption"),
            speaker_notes=cov.get("notes", f"Selamat pagi Bapak/Ibu, berikut paparan ringkas {badge_default.lower()}."),
        )
        content_specs = spec_list[1:]
        start_num = 2
    else:
        add_cover_slide(
            prs,
            theme,
            badge_text=badge_default,
            institution_title=inst.get("kampus", "POLITEKNIK KEUANGAN NEGARA STAN"),
            program_subtitle=f"{st['program_studi']}  ·  Konsentrasi {st.get('konsentrasi', '-')}",
            deck_title_lines=_split_title_lines(cfg["report"]["title"]),
            metadata_lines=[
                f"**Penyusun:** {st['name']} (NPM {st['npm']})",
                f"**Mitra Magang:** {mitra['nama_instansi']} ({mitra['unit_divisi']})",
                f"**DPM:** {sup['dpm_name']}   ·   **PL:** {sup['pl_name']}",
            ],
            page_label=f"Slide 1 / {total_slides}",
            speaker_notes=f"Selamat pagi Bapak/Ibu Dosen Pembimbing Magang dan Pembimbing Lapangan, izin memaparkan {badge_default.lower()}.",
        )
        content_specs = spec_list
        start_num = 2

    deck_label = f"{st['name']}  ·  {st.get('konsentrasi', '')}".strip(" ·")
    for offset, s in enumerate(content_specs):
        s_num = start_num + offset
        layout = (s.get("layout") or "left_narrative").lower()
        if layout == "closing":
            add_closing_slide(
                prs,
                theme,
                badge_text=s.get("badge", "EVALUASI & PENUTUP"),
                heading_lines=s.get("heading_lines") or ["Terima Kasih & Siap", "Menerima Masukan"],
                summary_items=s.get("summary") or [],
                contact_lines=s.get("contact") or [f"**{st['name']}** · NPM {st['npm']}"],
                page_label=f"Slide {s_num} / {total_slides}",
                closing_img_path=_resolve_asset(s.get("image"), base_dir),
                speaker_notes=s.get("notes", "Terima kasih atas perhatian dan masukan Bapak/Ibu pembimbing."),
            )
            continue

        slide = prs.slides.add_slide(prs.slide_layouts[6])
        add_chrome(
            slide,
            theme,
            section_label=s.get("section") or s.get("kicker") or "PEMBAHASAN MAGANG",
            title=s["title"],
            takeaway=s.get("takeaway", ""),
            sources=s.get("sources", []),
            page_label=f"Slide {s_num} / {total_slides}",
            deck_label=deck_label,
            speaker_notes=s.get("notes", ""),
        )
        if layout == "left_narrative":
            _render_left_narrative(slide, theme, s, base_dir)
        elif layout == "dark_left_items":
            _render_dark_left_items(slide, theme, s)
        elif layout == "circles_2col":
            _render_circles_2col(slide, theme, s, base_dir)
        elif layout == "grid_2x2":
            _render_grid_2x2(slide, theme, s)
        elif layout == "layered_flow":
            _render_layered_flow(slide, theme, s)
        elif layout == "chart_kpi":
            _render_chart_kpi(slide, theme, s, base_dir)
        elif layout == "table":
            _render_table_slide(slide, theme, s)
        else:
            _render_left_narrative(slide, theme, s, base_dir)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_path))


def main() -> int:
    parser = argparse.ArgumentParser(description="Build 100% editable editorial Magang Presentation (.pptx)")
    parser.add_argument("--config", type=pathlib.Path, default=pathlib.Path("magang_config.json"))
    parser.add_argument("--slides-json", type=pathlib.Path, default=None)
    parser.add_argument("--design-spec", type=pathlib.Path, default=pathlib.Path("04. Output/design_spec.json"))
    parser.add_argument("--output", type=pathlib.Path, default=pathlib.Path("04. Output/Paparan_Magang.pptx"))
    parser.add_argument("--mode", choices=("laporan", "proposal"), default="laporan")
    parser.add_argument("--force", action="store_true", help="Overwrite existing manually edited or untracked PPTX after user confirmation")
    args = parser.parse_args()

    from output_guard import check_overwrite_allowed, record_output

    ws_root = args.config.resolve().parent if args.config.exists() else SCRIPTS_DIR.parent
    check_overwrite_allowed(args.output, workspace_root=ws_root, force=args.force)

    cfg = json.loads(args.config.read_text(encoding="utf-8"))
    slides_spec = json.loads(args.slides_json.read_text(encoding="utf-8")) if args.slides_json and args.slides_json.exists() else None
    spec_path = args.design_spec if args.design_spec and args.design_spec.exists() else None
    theme = load_theme_from_config(args.config, spec_path)
    base_dir = args.slides_json.resolve().parent if args.slides_json else args.config.resolve().parent

    build_pptx(cfg, slides_spec, args.output, theme, base_dir=base_dir, mode=args.mode)
    record_output(args.output, workspace_root=ws_root, generator=f"build_magang_pptx.py:{args.mode}")
    print(f"BUILT_PPTX: {args.output.resolve()}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
