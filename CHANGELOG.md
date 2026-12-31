# Changelog (`my-gang-2627`)

All notable changes verified from Git history in `adamfadhlurahman/my-gang-2627`.

## `v1.3.0` (2026-12-31) - Quantitative & Qualitative App Bridges (Layer 1 Bundles + Layer 2 MCP Guide)
- **Layer 1: Built-in "Verify-Your-Own-App" Exporters (Zero MCP Required):**
  - Added `scripts/export_quant_bundle.py` (MIT): runnable bundles for **Stata** (`.dta` + `.do`), **SPSS** (`.sav` via optional `pyreadstat` + `.sps`), **EViews** (`.xlsx` + `.prg`), **R / RStudio / Jamovi / JASP** (`.csv` + `.R`), and **SmartPLS** (`.csv` + `model_spec.md`).
  - Added `scripts/export_qual_bundle.py` (MIT, 100% stdlib): open-standard **REFI-QDA** packages (`project.qdpx` + `codebook.qdc`) for **NVivo, ATLAS.ti, MAXQDA, and QualCoder** (plus `coding_matrix.csv` for **Dedoose/Excel**) with XML GUID validation and exact character-offset `PlainTextSelection`.
- **Layer 2: Optional Live MCP Guide & Auto-Detection:**
  - Added `docs/QUANT_QUAL_APPS.md` documenting license-verified MIT MCP servers and honest commercial/`LGPL-3.0` licensing notes.
  - Updated `scripts/setup_check.py` to detect locally installed desktop quant/qual apps and optional `pyreadstat`.

## `v1.2.2` (2026-12-28) - Smart PDF Reader v2.0 (Automated Table QA & Page-Split Detection)
- **Upgraded `scripts/read_pdf_smart.py` v2.0 (MIT):**
  - Removed unnecessary `pymupdf` import from `--tables` so table extraction runs purely on `pdfplumber` (MIT, zero AGPL dependency required).
  - Added `validate_table()` running **before** Markdown right-padding: flags `ragged_rows`, `merged_cell_suspect` (header `colspan` / body `rowspan` `None` gaps), `high_empty_ratio`, `numeric_drift` (shifted prose or collapsed adjacent decimal numbers), `empty_header`, and `single_col_table`.
  - Added `detect_page_splits()` (`repeated_header` / `headerless_continuation`), opt-in `--stitch-tables` (merges verified `repeated_header` chains with `[p. X-Y]` provenance), `--json` for `--tables`, and `--strict-tables` (exit code `2` on `TABLE_NEEDS_VISUAL_CHECK`).

## `v1.2.1` (2026-12-26) - Open-Access-First Auto-Download & Local-PDF Citation Gate
- **Upgraded `scripts/search_papers.py` v2.0 (MIT, stdlib-only):**
  - Defaults now enforce `--oa-only` ON and auto-download verified `%PDF-` full-text files straight into **`01. Mitra & Referensi/`** (`--download` ON by default; override: `--include-paywalled` / `--no-download`).
  - Added 5-layer legal OA waterfall: ALL OpenAlex `locations[]`, repository URL transforms (`arXiv`, `Europe PMC`/`PMC`, `bioRxiv`/`medRxiv`, `HAL`, `OJS` view->download), Semantic Scholar Graph API, optional Unpaywall (`--unpaywall-email` / `UNPAYWALL_EMAIL`), and OJS/DSpace `citation_pdf_url` discovery.
  - Enforced strict `%PDF-` magic-header + `>= 10 KB` verification (rejects HTML/paywall pages), atomic writes, and `LOCAL_CACHED` deduplication.
  - Added `01. Mitra & Referensi/_download_manifest.json` and gated `zotero_map.json`/`.ris`/`.bib` exports to **verified local PDFs only** by default (`--export-unverified` to override).
- **Local-First Paper Gate (`AGENTS.md`, `.agents/rules/magang-guard.md`):** agents must read downloaded PDFs from disk via `read_pdf_smart.py`; **no local PDF = no cite** unless uploaded by the student or explicitly approved as `[ABSTRACT_ONLY]`.

## `v1.2.0` (2026-12-24) - Smart PDF Reader
- Added MIT-licensed `scripts/read_pdf_smart.py`: TOC/scan-density inspection (`--toc`), 2-column reading order (`pymupdf4llm` -> `pymupdf` -> `pypdf`), ligature/hyphen/running-header cleanup, `[p. N]` anchors, `pdfplumber` Markdown tables (`--tables`), and scanned PDF gate (`[NEEDS_OCR]` + `--render-png`).
- Updated `requirements.txt` (`pdfplumber`, `pypdf`, safe `pymupdf4llm==0.3.4` note for Python 3.14+/3.15+), `AGENTS.md`, `THIRD_PARTY_NOTICES.md`, and `README.md`.

## `v1.1.0` (2026-12-19) - PPTX & Canva Cross-Track Editorial Craft
- Synced `v1.6.2` craft floor: `scripts/snap_canvas_bg.py`, `pptx_kit.py` (`highlight_rows`, `snap_bg_hex`, `text.parse_math = False`), `verify_pptx.py` (blocks fake `|` pipe tables, warns raw ASCII math & all-bold walls), and `canva-craft-playbook.md`.

## `v1.0.2` (2026-12-18) - Logbook & OOXML Reliability
- Fixed 6-column Logbook layout, OOXML schema ordering, and cross-drive temporary file replacement.

## `v1.0.1` (2026-12-14) - Output Guard & Research Skills
- Added SHA-256 anti-overwrite protection (`output_guard.py`) and mandatory confirmation rules.
- Bundled 7 quantitative/econometrics and research-design skills (`17` skills total).
- Clarified local-only scope (no Notion template or video walkthrough bundle).

## `v1.0.0` (2026-12-14) - Initial Public Release
- Local-first AGY/AI internship starter kit (`KEP-276/PKN/2025`): Proposal, 15+ CPMK/RPL mapping, 7 DOCX administrative forms, Word Report + Zotero, and PPTX/Canva slides.
