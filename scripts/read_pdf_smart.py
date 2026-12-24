#!/usr/bin/env python3
"""Smart, layout-aware, scan-detecting PDF reader for AI agent workflows (MIT).

Uses user-installed optional backends in priority order (no third-party code vendored):
  1. pymupdf4llm (AGPL-3.0 external pkg) : Best layout-aware Markdown + reading order + tables
  2. pymupdf     (AGPL-3.0 external pkg) : Fast block-sorted text + TOC + scan detection + PNG render
  3. pdfplumber  (MIT external pkg)      : Precision table extraction for financial/regulatory PDFs
  4. pypdf       (BSD-3 external pkg)    : Pure-Python zero-C fallback

Features:
  - `--toc` / `--stats` metadata & density scan (token-lean first pass on 50-300p PDFs)
  - `--pages "1-5,12"` page-anchored extraction (`[p. N]`) with `--max-chars` budget
  - Automatic scanned-PDF detection (`NEEDS_OCR` when mean chars/page < 40)
  - Optional `--render-png <dir>` to dump page PNGs for vision inspection on scanned PDFs
  - Ligature cleanup (`fi`/`fl`/`ff`), broken-hyphen rejoining, & running header/footer stripping
  - `--tables` mode using `pdfplumber` (MIT) to extract crisp Markdown tables
"""

from __future__ import annotations

import argparse
import collections
import json
import pathlib
import re
import sys

LIGATURE_MAP = str.maketrans({
    "\ufb00": "ff",
    "\ufb01": "fi",
    "\ufb02": "fl",
    "\ufb03": "ffi",
    "\ufb04": "ffl",
    "\ufb05": "st",
    "\ufb06": "st",
    "\u00a0": " ",
})

SCAN_MEAN_CHARS_THRESHOLD = 40
SCAN_PAGE_CHARS_THRESHOLD = 25


def parse_page_spec(spec: str | None, total_pages: int) -> list[int]:
    """Parse 1-indexed page spec like '1-5,8,12-14' into sorted unique 0-indexed indices."""
    if not spec or not spec.strip():
        return list(range(total_pages))
    selected: set[int] = set()
    for part in spec.split(","):
        p = part.strip()
        if not p:
            continue
        if "-" in p:
            a_s, b_s = p.split("-", 1)
            a = max(1, int(a_s.strip())) if a_s.strip() else 1
            b = min(total_pages, int(b_s.strip())) if b_s.strip() else total_pages
            for n in range(a, b + 1):
                selected.add(n - 1)
        else:
            n = int(p)
            if 1 <= n <= total_pages:
                selected.add(n - 1)
    return sorted(selected)


def clean_academic_text(text: str) -> str:
    """Normalize ligatures, join broken line-end hyphens, and collapse noisy whitespace."""
    if not text:
        return ""
    s = text.translate(LIGATURE_MAP)
    # Join lowercase word broken across a line break by hyphen (preserve real compound words)
    s = re.sub(r"([a-zA-Z]{2,})-\r?\n([a-z]{2,})", r"\1\2", s)
    s = re.sub(r"[ \t]+\r?\n", "\n", s)
    s = re.sub(r"\n{3,}", "\n\n", s)
    return s.strip()


def strip_running_headers_footers(pages_text: list[tuple[int, str]], min_repeat: int = 3) -> list[tuple[int, str]]:
    """Remove identical short first/last lines repeated across >= min_repeat pages."""
    if len(pages_text) < min_repeat:
        return pages_text
    edge_counts: collections.Counter[str] = collections.Counter()
    for _, body in pages_text:
        lines = [ln.strip() for ln in body.splitlines() if ln.strip()]
        seen_on_page: set[str] = set()
        for ln in (lines[:2] + lines[-2:]):
            norm = re.sub(r"\d+", "#", ln)
            if 4 <= len(ln) <= 95:
                seen_on_page.add(norm)
        for k in seen_on_page:
            edge_counts[k] += 1
    noisy = {k for k, v in edge_counts.items() if v >= min_repeat}
    if not noisy:
        return pages_text

    cleaned: list[tuple[int, str]] = []
    for pno, body in pages_text:
        lines = body.splitlines()
        non_empty_idxs = [i for i, ln in enumerate(lines) if ln.strip()]
        edge_idxs = set(non_empty_idxs[:2] + non_empty_idxs[-2:])
        out_lines = []
        for idx, ln in enumerate(lines):
            st = ln.strip()
            if idx in edge_idxs and 4 <= len(st) <= 95:
                if re.sub(r"\d+", "#", st) in noisy:
                    continue
            out_lines.append(ln)
        cleaned.append((pno, "\n".join(out_lines).strip()))
    return cleaned


def table_to_markdown(rows: list[list[str | None]]) -> str:
    clean_rows = []
    for row in rows:
        vals = [re.sub(r"\s+", " ", (c or "").translate(LIGATURE_MAP)).strip().replace("|", "\\|") for c in row]
        if any(vals):
            clean_rows.append(vals)
    if not clean_rows:
        return ""
    ncols = max(len(r) for r in clean_rows)
    padded = [r + [""] * (ncols - len(r)) for r in clean_rows]
    out = ["| " + " | ".join(padded[0]) + " |", "| " + " | ".join(["---"] * ncols) + " |"]
    for r in padded[1:]:
        out.append("| " + " | ".join(r) + " |")
    return "\n".join(out)


def detect_scan_status(pages_text: list[tuple[int, str]]) -> dict:
    if not pages_text:
        return {"mean_chars": 0.0, "empty_pages": 0, "total_checked": 0, "needs_ocr": True}
    lengths = [len(re.sub(r"\s+", "", txt)) for _, txt in pages_text]
    mean_c = sum(lengths) / len(lengths)
    empty_n = sum(1 for n in lengths if n < SCAN_PAGE_CHARS_THRESHOLD)
    needs_ocr = (mean_c < SCAN_MEAN_CHARS_THRESHOLD) or (empty_n / len(lengths) > 0.5)
    return {
        "mean_chars": round(mean_c, 1),
        "empty_pages": empty_n,
        "total_checked": len(lengths),
        "needs_ocr": needs_ocr,
    }


def _extract_pymupdf_columns(page) -> str:
    """Fallback reading-order extractor that separates headers, footers, and 2-column layouts."""
    blocks = page.get_text("blocks")
    text_blocks = [b for b in blocks if len(b) >= 7 and b[6] == 0 and (b[4] or "").strip()]
    if not text_blocks:
        return ""
    h = page.rect.height
    mid = page.rect.width * 0.5
    header_band = sorted([b for b in text_blocks if b[3] <= h * 0.085], key=lambda b: (b[1], b[0]))
    footer_band = sorted([b for b in text_blocks if b[1] >= h * 0.91], key=lambda b: (b[1], b[0]))
    body_blocks = [b for b in text_blocks if b not in header_band and b not in footer_band]

    left = [b for b in body_blocks if b[2] <= mid + 18]
    right = [b for b in body_blocks if b[0] >= mid - 18]
    spanning = [b for b in body_blocks if b not in left and b not in right]
    if len(left) >= 2 and len(right) >= 2:
        top_span = sorted([b for b in spanning if b[1] < h * 0.25], key=lambda b: (b[1], b[0]))
        bot_span = sorted([b for b in spanning if b[1] >= h * 0.25], key=lambda b: (b[1], b[0]))
        ordered = (
            header_band
            + top_span
            + sorted(left, key=lambda b: (b[1], b[0]))
            + sorted(right, key=lambda b: (b[1], b[0]))
            + bot_span
            + footer_band
        )
        return "\n\n".join(b[4].strip() for b in ordered)
    return page.get_text("text", sort=True)


def extract_stats_and_toc(pdf_path: pathlib.Path) -> dict:
    try:
        import pymupdf

        doc = pymupdf.open(str(pdf_path))
        toc = [{"level": lv, "title": title, "page": pg} for lv, title, pg in (doc.get_toc() or [])]
        sample_idxs = list(range(min(len(doc), 15)))
        sample_lens = [len(re.sub(r"\s+", "", doc[i].get_text("text"))) for i in sample_idxs]
        mean_sample = round(sum(sample_lens) / max(1, len(sample_lens)), 1)
        low_pages = [i + 1 for i, n in zip(sample_idxs, sample_lens) if n < SCAN_PAGE_CHARS_THRESHOLD]
        return {
            "file": str(pdf_path),
            "pages": len(doc),
            "size_kb": round(pdf_path.stat().st_size / 1024, 1),
            "metadata": {k: v for k, v in (doc.metadata or {}).items() if v},
            "toc": toc[:80],
            "sample_mean_chars_per_page": mean_sample,
            "sample_low_text_pages": low_pages,
            "likely_scanned": mean_sample < SCAN_MEAN_CHARS_THRESHOLD,
            "engine": "pymupdf",
        }
    except ImportError:
        from pypdf import PdfReader

        reader = PdfReader(str(pdf_path))
        sample_idxs = list(range(min(len(reader.pages), 15)))
        sample_lens = [len(re.sub(r"\s+", "", reader.pages[i].extract_text() or "")) for i in sample_idxs]
        mean_sample = round(sum(sample_lens) / max(1, len(sample_lens)), 1)
        return {
            "file": str(pdf_path),
            "pages": len(reader.pages),
            "size_kb": round(pdf_path.stat().st_size / 1024, 1),
            "metadata": {},
            "toc": [],
            "sample_mean_chars_per_page": mean_sample,
            "likely_scanned": mean_sample < SCAN_MEAN_CHARS_THRESHOLD,
            "engine": "pypdf",
        }


def extract_tables_pdfplumber(pdf_path: pathlib.Path, page_idxs: list[int]) -> list[tuple[int, list[str]]]:
    import pdfplumber

    out: list[tuple[int, list[str]]] = []
    with pdfplumber.open(str(pdf_path)) as pdf:
        for i in page_idxs:
            if i >= len(pdf.pages):
                continue
            tbls = pdf.pages[i].extract_tables() or []
            md_tbls = [md for t in tbls if (md := table_to_markdown(t))]
            if md_tbls:
                out.append((i + 1, md_tbls))
    return out


def extract_pages(pdf_path: pathlib.Path, page_spec: str | None, engine: str = "auto") -> tuple[str, int, list[tuple[int, str]]]:
    """Return (engine_used, total_pages, list[(1-indexed page, cleaned_text)])."""
    # Tier 1: pymupdf4llm (best layout-aware Markdown + tables)
    if engine in ("auto", "pymupdf4llm"):
        try:
            import pymupdf
            import pymupdf4llm

            doc = pymupdf.open(str(pdf_path))
            total = len(doc)
            idxs = parse_page_spec(page_spec, total)
            chunks = pymupdf4llm.to_markdown(doc, pages=idxs, page_chunks=True, show_progress=False)
            pages_out: list[tuple[int, str]] = []
            if isinstance(chunks, list):
                for ch, i in zip(chunks, idxs):
                    txt = ch.get("text", "") if isinstance(ch, dict) else str(ch)
                    pages_out.append((i + 1, clean_academic_text(txt)))
            else:
                pages_out.append((idxs[0] + 1 if idxs else 1, clean_academic_text(str(chunks))))
            return "pymupdf4llm", total, strip_running_headers_footers(pages_out)
        except ImportError:
            if engine == "pymupdf4llm":
                raise
        except Exception:
            if engine == "pymupdf4llm":
                raise

    # Tier 2: pymupdf with 2-column block sorting
    if engine in ("auto", "pymupdf"):
        try:
            import pymupdf

            doc = pymupdf.open(str(pdf_path))
            total = len(doc)
            idxs = parse_page_spec(page_spec, total)
            pages_out = [(i + 1, clean_academic_text(_extract_pymupdf_columns(doc[i]))) for i in idxs]
            return "pymupdf-columns", total, strip_running_headers_footers(pages_out)
        except ImportError:
            if engine == "pymupdf":
                raise

    # Tier 3: pypdf pure-Python fallback
    from pypdf import PdfReader

    reader = PdfReader(str(pdf_path))
    total = len(reader.pages)
    idxs = parse_page_spec(page_spec, total)
    pages_out = [(i + 1, clean_academic_text(reader.pages[i].extract_text() or "")) for i in idxs]
    return "pypdf", total, strip_running_headers_footers(pages_out)


def render_pages_png(pdf_path: pathlib.Path, page_idxs: list[int], out_dir: pathlib.Path, dpi: int = 160) -> list[str]:
    import pymupdf

    out_dir.mkdir(parents=True, exist_ok=True)
    doc = pymupdf.open(str(pdf_path))
    zoom = dpi / 72.0
    mat = pymupdf.Matrix(zoom, zoom)
    saved: list[str] = []
    for i in page_idxs:
        if i >= len(doc):
            continue
        pix = doc[i].get_pixmap(matrix=mat, alpha=False)
        dst = out_dir / f"{pdf_path.stem}_p{i + 1:03d}.png"
        pix.save(str(dst))
        saved.append(str(dst))
    return saved


def main() -> int:
    parser = argparse.ArgumentParser(description="Smart layout-aware PDF reader with scan detection and table extraction.")
    parser.add_argument("pdf", type=pathlib.Path, help="Path to PDF file")
    parser.add_argument("--pages", type=str, default=None, help="1-indexed page range, e.g. 1-5,8,12")
    parser.add_argument("--toc", action="store_true", help="Print metadata, TOC, and scan-density stats only")
    parser.add_argument("--tables", action="store_true", help="Extract tables as Markdown via pdfplumber (MIT)")
    parser.add_argument("--engine", choices=["auto", "pymupdf4llm", "pymupdf", "pypdf"], default="auto")
    parser.add_argument("--max-chars", type=int, default=24000, help="Hard output character budget (0 = unlimited)")
    parser.add_argument("--render-png", type=pathlib.Path, default=None, help="Render requested pages to PNG (for scanned PDFs)")
    parser.add_argument("--out", type=pathlib.Path, default=None, help="Optional output Markdown file")
    parser.add_argument("--json", action="store_true", help="Emit JSON metadata envelope for --toc")
    args = parser.parse_args()

    if not args.pdf.exists():
        print(f"[ERROR] PDF not found: {args.pdf}", file=sys.stderr)
        return 1

    if args.toc:
        info = extract_stats_and_toc(args.pdf)
        if args.json:
            print(json.dumps(info, indent=2, ensure_ascii=False))
        else:
            print(f"=== PDF INFO: {args.pdf.name} ===")
            print(f"Pages: {info['pages']} | Size: {info['size_kb']} KB | Engine: {info['engine']}")
            print(f"Sample mean chars/page: {info['sample_mean_chars_per_page']} | Likely scanned: {info['likely_scanned']}")
            if info["metadata"]:
                print("Metadata:", {k: info["metadata"][k] for k in list(info["metadata"])[:5]})
            if info["toc"]:
                print("TOC:")
                for item in info["toc"][:40]:
                    print(f"  {'  ' * max(0, item['level'] - 1)}- [p. {item['page']}] {item['title']}")
            else:
                print("TOC: (no embedded bookmarks)")
            if info["likely_scanned"]:
                print("[NEEDS_OCR] PDF appears image-only/scanned. Re-run with --render-png <dir> for vision inspection.")
        return 0

    if args.render_png:
        import pymupdf

        total = len(pymupdf.open(str(args.pdf)))
        idxs = parse_page_spec(args.pages, total)
        saved = render_pages_png(args.pdf, idxs, args.render_png)
        print(f"[OK] Rendered {len(saved)} PNG page(s) -> {args.render_png}")
        for s in saved[:10]:
            print("  ", s)
        return 0

    if args.tables:
        import pymupdf

        total = len(pymupdf.open(str(args.pdf)))
        idxs = parse_page_spec(args.pages, total)
        try:
            tbl_pages = extract_tables_pdfplumber(args.pdf, idxs)
        except ImportError:
            print("[ERROR] pdfplumber not installed. Run: pip install pdfplumber", file=sys.stderr)
            return 1
        blocks = []
        for pno, tbls in tbl_pages:
            for ti, md in enumerate(tbls, 1):
                blocks.append(f"### [p. {pno}] Table {ti}\n\n{md}")
        text = "\n\n".join(blocks) if blocks else "(No structured tables detected on requested pages.)"
        if args.out:
            args.out.parent.mkdir(parents=True, exist_ok=True)
            args.out.write_text(text + "\n", encoding="utf-8")
            print(f"[OK] Wrote {len(blocks)} table(s) -> {args.out}")
        else:
            print(text[: args.max_chars] if args.max_chars > 0 else text)
        return 0

    engine_used, total, pages_out = extract_pages(args.pdf, args.pages, engine=args.engine)
    scan = detect_scan_status(pages_out)

    parts = [
        f"<!-- pdf={args.pdf.name} | total_pages={total} | engine={engine_used} | mean_chars={scan['mean_chars']} -->"
    ]
    if scan["needs_ocr"]:
        parts.append(
            f"[NEEDS_OCR] Warning: {scan['empty_pages']}/{scan['total_checked']} requested pages have very little text "
            f"(mean {scan['mean_chars']} chars/page). Do NOT guess content. Re-run with `--render-png <dir>` to inspect visually."
        )
    for pno, body in pages_out:
        parts.append(f"\n## [p. {pno}]\n\n{body}")

    full = "\n".join(parts).strip()
    truncated = False
    if args.max_chars > 0 and len(full) > args.max_chars:
        full = full[: args.max_chars] + f"\n\n[TRUNCATED at {args.max_chars} chars. Narrow with --pages or raise --max-chars.]"
        truncated = True

    if args.out:
        args.out.parent.mkdir(parents=True, exist_ok=True)
        args.out.write_text(full + "\n", encoding="utf-8")
        print(f"[OK] engine={engine_used} | pages={len(pages_out)}/{total} | chars={len(full)} | needs_ocr={scan['needs_ocr']} -> {args.out}")
    else:
        print(full)
        if truncated:
            return 0
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
