#!/usr/bin/env python3
"""Smart, layout-aware, scan-detecting PDF reader for AI agent workflows (MIT).

Uses user-installed optional backends in priority order (no third-party code vendored):
  1. pymupdf4llm (AGPL-3.0 external pkg) : Best layout-aware Markdown + reading order + tables
  2. pymupdf     (AGPL-3.0 external pkg) : Fast block-sorted text + TOC + scan detection + PNG render
  3. pdfplumber  (MIT external pkg)      : Precision table extraction + automated QA (zero AGPL needed)
  4. pypdf       (BSD-3 external pkg)    : Pure-Python zero-C fallback

Features:
  - `--toc` / `--stats` metadata & density scan (token-lean first pass on 50-300p PDFs)
  - `--pages "1-5,12"` page-anchored extraction (`[p. N]`) with `--max-chars` budget
  - Automatic scanned-PDF detection (`NEEDS_OCR` when mean chars/page < 40)
  - Optional `--render-png <dir>` to dump page PNGs for vision inspection on scanned/flagged PDFs
  - Ligature cleanup (`fi`/`fl`/`ff`), broken-hyphen rejoining, & running header/footer stripping
  - `--tables` mode using `pdfplumber` (MIT, no pymupdf required) with automated table QA:
      * Pre-padding ragged row-length check (`merged_cell_suspect` / `ragged_rows`)
      * Header & body merged-cell gap (`None` / consecutive empty cells) and empty-ratio checks
      * Numeric-column drift & collapsed multi-number cell detection (e.g., `"12.3 45.6"`)
      * Cross-page split-table continuation detection (`repeated_header` / `headerless_continuation`)
      * Opt-in `--stitch-tables` (merges verified `repeated_header` splits), `--json`, & `--strict-tables`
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

# Matches single numeric/statistical values (currency, negatives, parens, %, p-values, regression stars)
_SINGLE_NUM_RE = re.compile(
    r"^[(\[\-+−~<>≤≥]?\s*(?:(?:rp|us\$|idr|usd|eur|€|\$|£)\s*)?"
    r"\d[\d.,]*\s*(?:%|bps|pp|x|m|b|k|t)?\s*[)\]]?\s*\*{0,3}$",
    re.IGNORECASE,
)
# Matches two+ standalone decimal/grouped numbers merged into one cell by a missed vertical border
_MERGED_NUMS_RE = re.compile(
    r"(?:^|\s)[(\-+−]?\d+(?:[.,]\d+)+%?[)\*]*\s+[(\-+−]?\d+(?:[.,]\d+)+%?[)\*]*(?:\s|$)"
)
_DASH_NA_RE = re.compile(r"^(?:[-−–—]+|n/?a|nil|none|\.{2,})$", re.IGNORECASE)
_CONT_HINT_RE = re.compile(r"\b(?:continued|cont\.?|lanjutan)\b", re.IGNORECASE)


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


def _norm_cell(cell: str | None) -> str:
    return re.sub(r"\s+", " ", (cell or "").translate(LIGATURE_MAP)).strip()


def _is_numeric_cell(val: str) -> bool:
    if not val:
        return False
    return bool(_SINGLE_NUM_RE.match(val))


def _row_type_signature(row: list[str]) -> list[str]:
    sig = []
    for v in row:
        if not v:
            sig.append("E")
        elif _is_numeric_cell(v) or _DASH_NA_RE.match(v):
            sig.append("N")
        else:
            sig.append("T")
    return sig


def _header_similarity(a: list[str], b: list[str]) -> float:
    if not a or not b or len(a) != len(b):
        return 0.0
    na = [re.sub(r"\s+", " ", x.lower()).strip() for x in a]
    nb = [re.sub(r"\s+", " ", x.lower()).strip() for x in b]
    matches = sum(1 for x, y in zip(na, nb) if x == y and x != "")
    denom = max(1, sum(1 for x, y in zip(na, nb) if x != "" or y != ""))
    return matches / denom


def clean_table_rows(rows: list[list[str | None]]) -> tuple[list[list[str]], list[list[str | None]]]:
    """Return (cleaned_str_rows, raw_kept_rows) dropping fully empty rows."""
    cleaned: list[list[str]] = []
    raw_kept: list[list[str | None]] = []
    for row in rows:
        vals = [_norm_cell(c) for c in row]
        if any(vals):
            cleaned.append(vals)
            raw_kept.append(list(row))
    return cleaned, raw_kept


def validate_table(rows: list[list[str | None]]) -> dict:
    """Validate raw pdfplumber table rows BEFORE padding to catch silent corruption.

    Detects:
      - ragged_rows: inconsistent column counts across rows (merged/dropped borders)
      - merged_cell_suspect: None/empty gaps inside headers or repeated rowspan None cells
      - high_empty_ratio: unusually sparse table (often missed layout or OCR noise)
      - numeric_drift: text leaking into numeric columns or two decimals merged in one cell
      - single_col_table / empty_header: likely callout boxes or missing header extraction
    """
    cleaned, raw_kept = clean_table_rows(rows)
    if not cleaned:
        return {
            "status": "NEEDS_VISUAL_CHECK",
            "issues": [{"code": "empty_table", "severity": "error", "detail": "No non-empty rows found."}],
            "raw_rows": 0,
            "min_cols": 0,
            "max_cols": 0,
            "empty_ratio": 1.0,
            "has_header": False,
        }

    row_lens = [len(r) for r in cleaned]
    min_cols = min(row_lens)
    max_cols = max(row_lens)
    total_cells = sum(len(r) for r in cleaned)
    empty_cells = sum(1 for r in cleaned for v in r if not v)
    empty_ratio = round(empty_cells / max(1, total_cells), 3)

    issues: list[dict] = []
    severity_rank = {"ok": 0, "warn": 1, "error": 2}
    worst = 0

    def flag(code: str, severity: str, detail: str) -> None:
        nonlocal worst
        issues.append({"code": code, "severity": severity, "detail": detail})
        worst = max(worst, severity_rank[severity])

    # 1. Pre-padding ragged row lengths
    if min_cols != max_cols:
        delta = max_cols - min_cols
        sev = "error" if delta >= 2 else "warn"
        flag(
            "ragged_rows",
            sev,
            f"column count varies from {min_cols} to {max_cols} across {len(cleaned)} rows (pre-padding)",
        )

    # 2. Single-column table (often a sidebar/box misclassified as a table)
    if max_cols == 1:
        flag("single_col_table", "warn", "only 1 column detected; may be a text box or misaligned layout")

    # 3. Header row checks (row 0)
    header = cleaned[0]
    raw_header = raw_kept[0]
    non_empty_hdr = sum(1 for v in header if v)
    has_header = non_empty_hdr > 0
    if not has_header:
        flag("empty_header", "warn", "header row is completely empty")
    elif max_cols >= 3:
        # Check for consecutive None/empty slots in header (classic colspan merge)
        none_hdr = sum(1 for c in raw_header if c is None)
        if none_hdr >= 1 and non_empty_hdr >= 1:
            flag(
                "merged_cell_suspect",
                "error",
                f"header contains {none_hdr} merged/null cell(s) across {len(header)} slots (possible colspan shift)",
            )
        elif sum(1 for v in header if not v) >= 2:
            empty_hdr = sum(1 for v in header if not v)
            flag(
                "merged_cell_suspect",
                "warn",
                f"header has {empty_hdr} empty cell(s) across {len(header)} slots",
            )

    # 4. Body rowspan None artifacts (consecutive None cells beneath a populated cell in the same column)
    if len(raw_kept) >= 3 and max_cols >= 2:
        rowspan_hits = 0
        in_rowspan = [False] * max_cols
        for ri in range(1, len(raw_kept)):
            prev_r = raw_kept[ri - 1]
            curr_r = raw_kept[ri]
            limit = min(max_cols, len(curr_r))
            for ci in range(limit):
                prev_val = _norm_cell(prev_r[ci]) if ci < len(prev_r) else ""
                if curr_r[ci] is None and (prev_val or in_rowspan[ci]):
                    rowspan_hits += 1
                    in_rowspan[ci] = True
                else:
                    in_rowspan[ci] = False
        if rowspan_hits >= 2:
            flag(
                "merged_cell_suspect",
                "warn",
                f"{rowspan_hits} body cell(s) are null beneath populated cells (possible rowspan merge)",
            )

    # 5. Sparse / empty cell ratio
    if empty_ratio >= 0.55:
        flag("high_empty_ratio", "error", f"{int(empty_ratio * 100)}% of cells are empty")
    elif empty_ratio >= 0.40:
        flag("high_empty_ratio", "warn", f"{int(empty_ratio * 100)}% of cells are empty")

    # 6. Numeric-column drift & collapsed multi-number cells
    body_rows = cleaned[1:]
    if len(body_rows) >= 3 and max_cols >= 2:
        merged_num_hits = 0
        drift_cols: list[int] = []
        for ci in range(max_cols):
            vals = [r[ci] for r in body_rows if ci < len(r) and r[ci]]
            if len(vals) < 3:
                continue
            num_cnt = 0
            text_hits = 0
            for v in vals:
                if _MERGED_NUMS_RE.search(v):
                    merged_num_hits += 1
                if _is_numeric_cell(v) or _DASH_NA_RE.match(v):
                    num_cnt += 1
                else:
                    text_hits += 1
            num_ratio = num_cnt / len(vals)
            # Dominant numeric column containing unexpected prose/text cells
            if num_ratio >= 0.65 and text_hits >= 1 and any(
                not _is_numeric_cell(v) and not _DASH_NA_RE.match(v) and len(v) >= 4
                for v in vals
            ):
                drift_cols.append(ci + 1)
        if merged_num_hits >= 1:
            flag(
                "numeric_drift",
                "error",
                f"{merged_num_hits} cell(s) contain multiple adjacent decimal numbers (missed vertical divider)",
            )
        elif drift_cols:
            cols_s = ",".join(str(c) for c in drift_cols)
            flag(
                "numeric_drift",
                "warn",
                f"dominant numeric column(s) [{cols_s}] contain unexpected non-numeric entries (check column alignment)",
            )

    status = "NEEDS_VISUAL_CHECK" if worst >= 2 else ("WARN" if worst == 1 else "PASS")
    return {
        "status": status,
        "issues": issues,
        "raw_rows": len(cleaned),
        "min_cols": min_cols,
        "max_cols": max_cols,
        "empty_ratio": empty_ratio,
        "has_header": has_header,
    }


def table_to_markdown(rows: list[list[str | None]]) -> str:
    clean_rows, _ = clean_table_rows(rows)
    if not clean_rows:
        return ""
    escaped = [[v.replace("|", "\\|") for v in r] for r in clean_rows]
    ncols = max(len(r) for r in escaped)
    padded = [r + [""] * (ncols - len(r)) for r in escaped]
    out = ["| " + " | ".join(padded[0]) + " |", "| " + " | ".join(["---"] * ncols) + " |"]
    for r in padded[1:]:
        out.append("| " + " | ".join(r) + " |")
    return "\n".join(out)


def detect_page_splits(entries: list[dict]) -> list[dict]:
    """Detect likely tables split across consecutive pages (p -> p+1).

    Each entry needs: `page`, `table_index`, `cleaned_rows`, `qa`.
    Marks matched pairs with `split_info` and returns a summary list of split pairs.
    """
    split_pairs: list[dict] = []
    if len(entries) < 2:
        return split_pairs

    by_page: dict[int, list[dict]] = collections.defaultdict(list)
    for e in entries:
        by_page[e["page"]].append(e)

    for pno in sorted(by_page.keys()):
        nxt = pno + 1
        if nxt not in by_page:
            continue
        prev = by_page[pno][-1]
        curr = by_page[nxt][0]
        p_cols = prev["qa"]["max_cols"]
        c_cols = curr["qa"]["max_cols"]
        if p_cols < 2 or p_cols != c_cols:
            continue
        p_rows = prev["cleaned_rows"]
        c_rows = curr["cleaned_rows"]
        if not p_rows or not c_rows:
            continue

        sim = _header_similarity(p_rows[0], c_rows[0])
        reason = ""
        if sim >= 0.85:
            reason = "repeated_header"
        else:
            # Headerless continuation: first row of page N+1 matches numeric/text signature of body rows on page N
            c_sig = _row_type_signature(c_rows[0])
            p_body = p_rows[1:] if len(p_rows) > 1 else p_rows
            matching_rows = sum(1 for r in p_body if _row_type_signature(r) == c_sig)
            has_num_cols = c_sig.count("N") >= 1
            if has_num_cols and matching_rows / len(p_body) >= 0.5 and len(c_rows[0]) == p_cols:
                hdr_hint = any(_CONT_HINT_RE.search(x) for x in c_rows[0])
                # Avoid false positives on two completely different summary tables starting with headers
                if hdr_hint or c_sig[0] in ("T", "N"):
                    reason = "headerless_continuation"

        if reason:
            pair = {
                "from_page": pno,
                "from_table": prev["table_index"],
                "to_page": nxt,
                "to_table": curr["table_index"],
                "reason": reason,
                "cols": p_cols,
                "header_similarity": round(sim, 2),
            }
            split_pairs.append(pair)
            prev["split_next"] = pair
            curr["split_prev"] = pair
    return split_pairs


def stitch_split_tables(entries: list[dict], split_pairs: list[dict]) -> list[dict]:
    """Opt-in merge of high-confidence `repeated_header` consecutive-page splits."""
    merge_map: dict[tuple[int, int], tuple[int, int]] = {}
    for sp in split_pairs:
        if sp["reason"] == "repeated_header":
            merge_map[(sp["to_page"], sp["to_table"])] = (sp["from_page"], sp["from_table"])

    merged: list[dict] = []
    idx_lookup: dict[tuple[int, int], dict] = {}
    for e in entries:
        key = (e["page"], e["table_index"])
        if key in merge_map:
            parent_key = merge_map[key]
            # Follow chains of 3+ page tables
            while parent_key in merge_map:
                parent_key = merge_map[parent_key]
            parent = idx_lookup.get(parent_key)
            if parent is not None:
                # Drop repeated header row when stitching
                parent["raw_rows"].extend(e["raw_rows"][1:])
                parent["cleaned_rows"].extend(e["cleaned_rows"][1:])
                parent["end_page"] = e["page"]
                parent["stitched_from"] = parent.get("stitched_from", [parent["page"]]) + [e["page"]]
                parent["qa"] = validate_table(parent["raw_rows"])
                parent["markdown"] = table_to_markdown(parent["raw_rows"])
                continue
        item = dict(e)
        item["end_page"] = e["page"]
        merged.append(item)
        idx_lookup[key] = item
    return merged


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


def extract_tables_pdfplumber(
    pdf_path: pathlib.Path,
    page_spec: str | None = None,
    stitch: bool = False,
) -> dict:
    """Extract tables via pdfplumber (MIT, no pymupdf required) with automated QA & split detection."""
    import pdfplumber

    entries: list[dict] = []
    with pdfplumber.open(str(pdf_path)) as pdf:
        total = len(pdf.pages)
        page_idxs = parse_page_spec(page_spec, total)
        for i in page_idxs:
            if i >= total:
                continue
            tbls = pdf.pages[i].extract_tables() or []
            ti = 0
            for raw_rows in tbls:
                cleaned, raw_kept = clean_table_rows(raw_rows)
                if not cleaned:
                    continue
                ti += 1
                qa = validate_table(raw_kept)
                entries.append({
                    "page": i + 1,
                    "end_page": i + 1,
                    "table_index": ti,
                    "raw_rows": raw_kept,
                    "cleaned_rows": cleaned,
                    "qa": qa,
                    "markdown": table_to_markdown(raw_kept),
                })

    split_pairs = detect_page_splits(entries)
    final_entries = stitch_split_tables(entries, split_pairs) if stitch else entries

    summary = {
        "file": str(pdf_path.name),
        "total_pages": total,
        "total_tables": len(final_entries),
        "pass": sum(1 for e in final_entries if e["qa"]["status"] == "PASS"),
        "warn": sum(1 for e in final_entries if e["qa"]["status"] == "WARN"),
        "needs_visual_check": sum(1 for e in final_entries if e["qa"]["status"] == "NEEDS_VISUAL_CHECK"),
        "split_pairs": len(split_pairs),
        "stitched": stitch,
    }
    return {"summary": summary, "split_pairs": split_pairs, "tables": final_entries}


def format_tables_markdown(result: dict) -> str:
    summary = result["summary"]
    tables = result["tables"]
    if not tables:
        return "(No structured tables detected on requested pages.)"

    lines = [
        f"<!-- tables_summary: total={summary['total_tables']} | pass={summary['pass']} "
        f"| warn={summary['warn']} | needs_visual_check={summary['needs_visual_check']} "
        f"| split_pairs={summary['split_pairs']} | stitched={summary['stitched']} -->"
    ]
    for e in tables:
        qa = e["qa"]
        p_label = (
            f"p. {e['page']}-{e['end_page']}"
            if e.get("end_page", e["page"]) != e["page"]
            else f"p. {e['page']}"
        )
        badge = ""
        if qa["status"] == "NEEDS_VISUAL_CHECK":
            badge = " [TABLE_NEEDS_VISUAL_CHECK]"
        elif qa["status"] == "WARN":
            badge = " [TABLE_WARN]"
        cols_s = (
            str(qa["max_cols"])
            if qa["min_cols"] == qa["max_cols"]
            else f"{qa['min_cols']}-{qa['max_cols']}"
        )
        issue_codes = ",".join(dict.fromkeys(it["code"] for it in qa["issues"]))
        meta = (
            f"<!-- table_qa={qa['status']} | rows={qa['raw_rows']} | cols={cols_s} "
            f"| empty={qa['empty_ratio']}"
            + (f" | issues={issue_codes}" if issue_codes else "")
            + " -->"
        )
        block = [f"### [{p_label}] Table {e['table_index']}{badge}", meta]

        warnings: list[str] = []
        if qa["status"] in ("NEEDS_VISUAL_CHECK", "WARN"):
            details = "; ".join(f"{it['code']} ({it['detail']})" for it in qa["issues"])
            warnings.append(
                f"> [{ 'TABLE_NEEDS_VISUAL_CHECK' if qa['status'] == 'NEEDS_VISUAL_CHECK' else 'TABLE_WARN' }] "
                f"{details}. Verify visually (`--pages {e['page']} --render-png <dir>`) before citing numbers."
            )
        if not summary["stitched"]:
            if "split_next" in e:
                sp = e["split_next"]
                warnings.append(
                    f"> [POSSIBLE_PAGE_SPLIT] May continue on p. {sp['to_page']} Table {sp['to_table']} "
                    f"({sp['reason']}). Re-run with `--stitch-tables` or verify visually."
                )
            if "split_prev" in e:
                sp = e["split_prev"]
                warnings.append(
                    f"> [POSSIBLE_PAGE_SPLIT] May continue from p. {sp['from_page']} Table {sp['from_table']} "
                    f"({sp['reason']})."
                )
        if warnings:
            block.extend(warnings)
        block.append("")
        block.append(e["markdown"])
        lines.append("\n".join(block))
    return "\n\n".join(lines)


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
    parser = argparse.ArgumentParser(description="Smart layout-aware PDF reader with scan detection, table extraction, and automated table QA.")
    parser.add_argument("pdf", type=pathlib.Path, help="Path to PDF file")
    parser.add_argument("--pages", type=str, default=None, help="1-indexed page range, e.g. 1-5,8,12")
    parser.add_argument("--toc", action="store_true", help="Print metadata, TOC, and scan-density stats only")
    parser.add_argument("--tables", action="store_true", help="Extract tables as Markdown via pdfplumber (MIT) with automated QA validation")
    parser.add_argument("--stitch-tables", action="store_true", help="With --tables, merge high-confidence repeated_header splits across consecutive pages")
    parser.add_argument("--strict-tables", action="store_true", help="With --tables, exit with code 2 if any table is flagged NEEDS_VISUAL_CHECK")
    parser.add_argument("--engine", choices=["auto", "pymupdf4llm", "pymupdf", "pypdf"], default="auto")
    parser.add_argument("--max-chars", type=int, default=24000, help="Hard output character budget (0 = unlimited)")
    parser.add_argument("--render-png", type=pathlib.Path, default=None, help="Render requested pages to PNG (for scanned/flagged PDFs)")
    parser.add_argument("--out", type=pathlib.Path, default=None, help="Optional output Markdown/JSON file")
    parser.add_argument("--json", action="store_true", help="Emit JSON envelope for --toc or --tables")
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
        try:
            result = extract_tables_pdfplumber(args.pdf, page_spec=args.pages, stitch=args.stitch_tables)
        except ImportError:
            print("[ERROR] pdfplumber not installed. Run: pip install pdfplumber", file=sys.stderr)
            return 1

        if args.json:
            json_tables = []
            for e in result["tables"]:
                json_tables.append({
                    "page": e["page"],
                    "end_page": e.get("end_page", e["page"]),
                    "table_index": e["table_index"],
                    "qa": e["qa"],
                    "markdown": e["markdown"],
                    "split_next": e.get("split_next"),
                    "split_prev": e.get("split_prev"),
                })
            text = json.dumps(
                {"summary": result["summary"], "split_pairs": result["split_pairs"], "tables": json_tables},
                indent=2,
                ensure_ascii=False,
            )
        else:
            text = format_tables_markdown(result)

        if args.out:
            args.out.parent.mkdir(parents=True, exist_ok=True)
            args.out.write_text(text + "\n", encoding="utf-8")
            s = result["summary"]
            print(
                f"[OK] Wrote {s['total_tables']} table(s) "
                f"(pass={s['pass']}, warn={s['warn']}, needs_visual_check={s['needs_visual_check']}, split_pairs={s['split_pairs']}) -> {args.out}"
            )
        else:
            print(text[: args.max_chars] if args.max_chars > 0 and not args.json else text)

        if args.strict_tables and result["summary"]["needs_visual_check"] > 0:
            return 2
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
