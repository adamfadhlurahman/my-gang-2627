# My-Gang 2627 — AI Internship Starter Kit (STUN Edition)

[![CI](https://github.com/adamfadhlurahman/my-gang-2627/actions/workflows/ci.yml/badge.svg)](https://github.com/adamfadhlurahman/my-gang-2627/actions/workflows/ci.yml)
[![Release](https://img.shields.io/github/v/release/adamfadhlurahman/my-gang-2627?color=brightgreen)](https://github.com/adamfadhlurahman/my-gang-2627/releases/latest)
[![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-blue.svg)](https://www.python.org/downloads/)
[![License: MIT](https://img.shields.io/badge/license-MIT-green.svg)](LICENSE)

An end-to-end automated internship documentation, CPMK/RPL mapping, administrative form generation, report writing, and presentation system powered by **Antigravity (AGY)** and tailored for **STUN** students under **`KEP-276/PKN/2025`** (built for D-IV Akuntansi Sektor Publik and adaptable to any study program).

Designed specifically for **complete beginners with zero prior knowledge of AI agents, Git, or Python**, whether you are **starting before your internship with no Proposal yet ("from zero")**, **currently interning with raw daily logs or Excel notes**, or **finishing up and needing submission-ready Word reports, 7 official forms, live Zotero citations, and editable presentation slides**.

> **Scope Note (Focused & Lightweight Kit):** **My-Gang 2627** is intentionally built as a lighter, local-first internship toolkit rather than a full thesis suite. Everything runs directly inside your laptop folder (`Proposal`, `CPMK/RPL`, `7 KEP-276 Forms`, `Empirical/Literature Research`, `Word Report`, `Zotero/Mendeley`, and `PPT/Canva`). It intentionally **does not include** a companion Notion database template, Obsidian vault sync setup, or a video walkthrough.

---

## Quick Start in 4 Easy Steps

1. **Download or Clone This Folder** to your computer (e.g., `D:\My_Gang_2627\`):
   - Using Git: `git clone https://github.com/adamfadhlurahman/my-gang-2627.git`
   - Or click **Code -> Download ZIP** and extract it.
   - Open the folder in **Antigravity (AGY)**, **Claude Code**, **OpenAI Codex CLI/App**, **Cursor**, or **Gemini CLI**.
   - *(ChatGPT Web users: upload the ZIP and ask ChatGPT to extract it and follow `AGENTS.md`.)*
2. **Install Core Prerequisites (One-Time Setup):**
   - Install **Python 3.10+** (check *"Add Python to PATH"* on Windows).
   - Run `scripts/setup.ps1` (Windows) or `bash scripts/setup.sh` (macOS/Linux)—or simply ask your AI agent to run `scripts/setup_check.py` and install any missing packages automatically.
   - *(If you already installed Python packages and skills from an earlier STUN starter kit, `setup_check.py` skips redundant steps automatically.)*
3. **Say Hello in Your Agent Chat:**
   - **Pre-Internship (From Zero, No Proposal Yet):**
     > *"Halo, aku belum mulai magang dan belum punya proposal. Konsentrasiku Audit/PPPN/Sisfo, bantu pilih unit mitra, petakan 15+ CPMK, dan susunkan Proposal Magang dari nol."*
   - **Active / Completed Internship (Have Proposal or Raw Work Notes):**
     > *"Halo, ini bahan kerja/proposal/catatan logbook magangku (di folder `01.` dan `02.`). Tolong cek kesiapan laptopku, petakan CPMK, rapikan semua form KEP-276, dan susun Laporan Magang serta PPT sampai beres."*
4. **Follow the Guided Workflow (Phase 0 to Phase 4):**
   Just answer your agent's plain-Indonesian questions. Your agent handles CPMK validation, Excel/note-to-logbook formatting, confidential PII redaction, Word field refreshes, Zotero linking, and `.pptx` visual QA behind the scenes.

---

## Universal AI Agent Compatibility

| AI Agent / Harness | Entry File Loaded Automatically | Compatibility Notes |
|---|---|---|
| **Antigravity (AGY)** | `AGENTS.md`, `GEMINI.md`, `.agents/rules/magang-guard.md` | Full native automation (recommended). |
| **Claude Code** | `CLAUDE.md` -> `@AGENTS.md` + `.agents/skills/` | Full workflow & local scripts supported. |
| **OpenAI Codex CLI / App** | `AGENTS.md` + `.agents/skills/` | Full native discovery & terminal automation. |
| **Cursor** | `AGENTS.md` + `.agents/skills/` | Full native skill & script execution. |
| **Gemini CLI** | `GEMINI.md` + `AGENTS.md` + `.agents/skills/` | Full native workspace discovery. |
| **ChatGPT Web (Code Sandbox)** | Upload ZIP + prompt *"Follow `AGENTS.md`"* | Builds `.docx`, forms, & `.pptx`; refresh TOC manually (`Ctrl+A -> F9`) in Word afterward. |

---

## Complete End-to-End Workflow (Phase 0 -> Phase 4)

| Phase | What Happens | Can Start Directly Here? |
|---|---|---|
| **Phase 0 (Onboarding & Pre-Internship Guide)** | Runs `setup_check.py`, scans existing files, builds `magang_config.json`, calibrates your author voice (`05. Voice Reference/`), and—if you have no proposal yet—helps choose a partner unit, checks 20 CPMK alignment, and exports **`Proposal_Magang.docx`**. | Yes (from zero or existing files) |
| **Phase 1 (CPMK & RPL Magang I)** | Maps your daily tasks/projects to **15+ of 20 CPMKs (75%)** including all mandatory & concentration-specific CPMKs (`Audit`/`PPPN`/`Sisfo` or `custom_cpmk_catalog`), proactively closes any CPMK gaps, and builds **`Lembar_Penilaian_RPL_Asesor.docx` (Lampiran C)**. | Yes |
| **Phase 2 (All 7 Official `KEP-276` Forms)** | Transforms raw notes/WhatsApp logs/Excel dumps into formal Indonesian and generates every official form separately in `04. Output/`. | Yes (standalone form mode supported) |
| **Phase 3 (Report Drafting Bab I–IV)** | Reuses your Proposal (if any), enriches unit profile/org chart (`Gambar II.1` square-box vector chart) via official web sources, optionally finds 5–10 scholarly papers + policy news (plus full econometrics/data modeling when your internship topic involves empirical research), drafts deep Chapters I–IV + Abstracts + Appendices, and audits pronouns/anti-AI/anonymization. | Yes |
| **Phase 4 (Compile `.docx`, Verify & `.pptx`)** | Compiles submission-ready **`Laporan_Magang.docx`** (`4-3-4-3 cm`, `7.5 cm` chapter tops, native Word multilevel numbering, live Zotero fields), refreshes TOC/TOF via Word COM, verifies `verify_magang_docx.py`, and builds an editable **`Paparan_Magang.pptx`** across 3 design tracks. | Yes |

---

## All 7 Official `KEP-276/PKN/2025` Forms Built Out of the Box

Run individually or all at once (`python scripts/build_forms_docx.py --form all`), faithfully matching the official `KEP-276/PKN/2025` appendix templates:

1. **Lampiran C — Form Asesor (`Lembar_Penilaian_RPL_Asesor.docx`):** Single-page official RPL work-experience assessment sheet covering all 20 CPMKs, merged concentration rules, and pre-filled supporting evidence (`--form rpl`).
2. **Lampiran D — Form DPM (`Lembar_Penilaian_DPM.docx`):** Presentation & Report evaluation form with all 5 official rubric indicators (`--form penilaian_dpm`).
3. **Lampiran E — Form PL (`Lembar_Penilaian_PL.docx`):** 2-page Field Supervisor evaluation form (`Part A: 70% Implementation` across 20 CPMKs + `Part B: 30% Report & Presentation`, `--form penilaian_pl`).
4. **Lampiran G — Formulir Peminatan Magang (`Formulir_Peminatan_Magang.docx`):** Complete 11-row placement preference form (`--form peminatan`).
5. **Lampiran H — Logbook Aktivitas Mahasiswa (`Logbook_Magang.docx`):** Formal activity logbook with repeated multi-page table headers and italicized English terms (`--form logbook`).
6. **Lampiran I — Lembar Konsultasi Magang DPM & PL (`Lembar_Konsultasi_DPM.docx` & `Lembar_Konsultasi_PL.docx`):** Separate DPM & Field Supervisor consultation sheets (`min. 4 sessions each`) featuring authentic vertically merged `Realisasi` / `Rencana` rows and `Catatan` + `Mengetahui` signature box (`--form konsultasi`).

---

## Presentation Tracks & Anti-AI-Slop Guarantees (Phase 4)

Once your `Laporan_Magang.docx` is finalized, **My-Gang 2627** generates a 100% native editable `.pptx` deck (`04. Output/Paparan_Magang.pptx`) or edits your Canva presentation directly:

1. **Default STUN Editorial (`stan_default`):** Clean crisp canvas (`#FFFFFF`), dual-tone Navy (`#002060`) & Gold (`#E5CE1A`), borderless 300 DPI Matplotlib charts with Indonesian decimal commas, native org/flow diagrams, oral Bahasa Indonesia Speaker Notes, and `verify_pptx.py` + `render_pptx_qa.py` visual checks.
2. **Custom Template Clone & Upgrade (`custom_adapted`):** Drop any reference `.pptx`, PDF, or screenshot into `templates/custom_pptx_reference/` -> `inspect_pptx_design.py` extracts exact visual tokens while enforcing WCAG `>= 4.5:1` contrast, legible typography (`>= 10 pt` body), and varied slide rhythms.
3. **Direct Canva Link / Brand Kit (`canva_link`):** Share a Canva URL (`canva.com/design/D...`) to edit slides directly via Official Canva MCP / `@canva/cli` or export `.pptx` into Track 2 for precision verification.

---

## Strict Compliance & Privacy Guardrails

* **Pasal 34 UU KUP / `KEP-276` Confidentiality:** Strictly redacts confidential taxpayer, auditee, NPWP, and non-public entity identifiers across reports, charts, appendices, and slides.
* **Formatting Fidelity (`KEP-276/PKN/2025`):** A4 paper, `4-3-4-3 cm` margins (`7.5 cm` top on every `BAB` start), `Times New Roman 12 pt`, automatic Word `word/numbering.xml` headings (`1.1`, `3.1.1`) and lists, one-line cover-to-pengesahan TTE spacing, black-and-white PKN STAN cover emblem, and live Zotero fields (`ADDIN ZOTERO_ITEM CSL_CITATION` + `ADDIN ZOTERO_BIBL`, plus Mendeley `.bib`/`.ris` support).
* **Anti-AI Prose & Author Voice:** Calibrates against your own writing in `05. Voice Reference/`, enforces formal Indonesian (`humanizer-indonesia`), bans first/second-person pronouns (`saya`, `aku`, `kita`, `kami`, `Anda`), and checks every draft with `scripts/audit_manuscript.py`.

---

## Workspace Folder Structure

* `01. Mitra & Referensi/` — Place partner agency profiles, your internship Proposal, regulations, and anonymized unit documents here.
* `02. Logbook & Konsultasi/` — Raw notes or JSON inputs plus bundled `*.example.json` templates for all forms (`peminatan`, `logbook`, `konsultasi_dpm`, `konsultasi_pl`, `rpl_evidence`).
* `03. Drafts/` — Markdown chapters (`00_Kata_Pengantar.md`, `01_Bab_1...`–`04_Bab_4...`, `99_Lampiran.md`), optional `optional_proposal/`, and `slides_spec.json`.
* `04. Output/` — Generated `Proposal_Magang.docx`, `Laporan_Magang.docx`, all 7 official `.docx` forms, and `Paparan_Magang.pptx`.
* `05. Voice Reference/` — Place 1–2 of your own earlier essays/KTTA here for writing-style calibration.
* `.agents/skills/` — **17 bundled skills** covering end-to-end orchestration, academic writing, literature discovery, research design, and quantitative econometrics (`magang-autopilot`, `pkn-stan-magang-writer`, `magang-pptx-builder`, `canva-magang-studio`, `humanizer-indonesia`, `academic-writing-skills`, `lit-review-assistant`, `paper-review`, `paper-summarize`, `research-hub`, `gap-to-topic`, `research-design-helper`, `working-with-data`, `python-panel-data`, `r-econometrics`, `stata-regression`, `econ-visualization`).
* `scripts/` — **24 Python/shell utilities** (`build_forms_docx.py`, `build_magang_docx.py`, `verify_magang_docx.py`, `update_word_fields.py`, `cpmk_rpl_mapper.py`, `audit_manuscript.py`, `generate_org_chart.py`, `search_papers.py`, `build_zotero_map.py`, `export_quant_bundle.py`, `export_qual_bundle.py`, `build_magang_pptx.py`, `pptx_kit.py`, `inspect_pptx_design.py`, `verify_pptx.py`, `render_pptx_qa.py`, `setup_check.py`, and more). See [`docs/QUANT_QUAL_APPS.md`](./docs/QUANT_QUAL_APPS.md) for **Stata/SPSS/EViews/R/Jamovi/SmartPLS & NVivo/ATLAS.ti/MAXQDA/QualCoder/Dedoose** bridges.
* `templates/` — Official PKN STAN emblems (`assets/`) and `custom_pptx_reference/` drop-in folder for custom deck styling.

---


## Upgraded Smart PDF Reader (`scripts/read_pdf_smart.py`)

All PDF workflows route through an MIT-licensed, layout-aware PDF reader instead of raw text dumping:
- **TOC & Scan Density First (`--toc`):** Inspects bookmarks, page count, and character density before reading large 50-300+ page guidelines or regulations.
- **Multi-Column & Layout Fidelity (`--pages "1-5,12"`):** Priority waterfall (`pymupdf4llm` -> 2-column block-sorted `pymupdf` -> `pypdf`) with ligature cleanup, broken-hyphen rejoining, running header/footer stripping, and `[p. N]` citation anchors.
- **Precision Tables + Automated QA (`--tables`, `--stitch-tables`, `--strict-tables`, `--json`):** Extracts regression, financial, and regulatory tables purely via `pdfplumber` (MIT, zero `pymupdf` needed), validates pre-padding row widths, merged-cell `colspan`/`rowspan` gaps, sparse fill, numeric-column drift, collapsed multi-number cells, and consecutive-page splits (`repeated_header` / `headerless_continuation`), and exits `2` on `TABLE_NEEDS_VISUAL_CHECK` under `--strict-tables`.
- **Scanned PDF Safety Gate:** Automatically flags image-only PDFs with `[NEEDS_OCR]` and exports PNG pages (`--render-png <dir>`) for vision inspection instead of guessing from empty text.

*(Permissive defaults in `requirements.txt`: `pdfplumber` (MIT) & `pypdf` (BSD-3-Clause). Optional `pymupdf` / `pymupdf4llm==0.3.4` (AGPL-3.0) live separately in `requirements-agpl-optional.txt` so commercial operators can avoid AGPL exposure. See `THIRD_PARTY_NOTICES.md`.)*

## License & Third-Party Attributions

* **Original Starter Kit Components:** Licensed under the **MIT License** ([`LICENSE`](./LICENSE)), Copyright (c) 2026 Adam Fadhlurahman.
* **Bundled Open-Source Skills:** Every third-party skill keeps its original copyright header and `LICENSE` / `NOTICE` file intact inside `.agents/skills/`. Full details live in [`THIRD_PARTY_NOTICES.md`](./THIRD_PARTY_NOTICES.md):

| Upstream Project | Author / Maintainer | License | Bundled Modules |
| :--- | :--- | :--- | :--- |
| [`adhiprib/humanizer-indonesia`](https://github.com/adhiprib/humanizer-indonesia) | Pribadi Mumpuni Adhi (`@adhiprib`) | **MIT License** | `.agents/skills/humanizer-indonesia/` |
| [`WenyuChiou/ai-research-skills`](https://github.com/WenyuChiou/ai-research-skills) | Wenyu Chiou (`@WenyuChiou`) | **MIT License** | `academic-writing-skills`, `paper-summarize`, `paper-review`, `gap-to-topic`, `research-design-helper`, `research-hub/references/` |
| [`JonasWeinert/EconAgentSkills`](https://github.com/JonasWeinert/EconAgentSkills) | Jonas Weinert (`@JonasWeinert`) | **CC0 1.0 Universal** | `lit-review-assistant`, `working-with-data`, `python-panel-data`, `r-econometrics`, `stata-regression`, `econ-visualization` |
| [`canva-sdks/canva-skills`](https://github.com/canva-sdks/canva-skills) | Canva | **Apache License 2.0** | `.agents/skills/canva-magang-studio/` (`LICENSE` & `NOTICE` preserved) |

---

## Support (Optional)

This kit is 100% free & MIT-licensed. If it saves you time preparing your internship report and forms, optional creator support for AI token & testing costs is always appreciated via [Saweria](https://saweria.co/adamfadhlurahman).
