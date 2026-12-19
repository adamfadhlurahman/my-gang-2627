---
name: magang-pptx-builder
description: >
  Builds 100% native editable, editorial-grade PKN STAN Magang & Proposal Magang
  PowerPoint decks (`04. Output/Paparan_Magang.pptx`). Supports Default PKN STAN
  Editorial Navy-Gold, strict Custom User Design Adaptation (`templates/custom_pptx_reference/`),
  and Canva Studio, complete with 300 DPI charts, anti-AI Indonesian prose, speaker notes,
  citation parity audit (`verify_pptx.py`), and mandatory PNG visual QA (`render_pptx_qa.py`).
---

# Magang Editable PPTX Builder (`Proposal` & `Evaluasi Laporan Magang`)

Activate whenever the student needs presentation slides (`.pptx` or Canva) after finishing their Proposal Magang or after their **Laporan Magang (`.docx`)** is 100% finalized (30% evaluation weight under `KEP-276/PKN/2025`).

> **Golden Beginner Rule:** Never expose raw Python scripts or XML/CSS jargon in chat. Offer the 3 visual design tracks in friendly Bahasa Indonesia, run all inspection, verification, and PNG QA loops behind the scenes, and deliver a deck the student can freely edit directly inside PowerPoint or Google Slides.

---

## 1. Mandatory User Choice Gate (3 Design Tracks)

Before designing slides, check `magang_config.json` (`presentation.design_mode`). If not set, ask the student in plain Bahasa Indonesia:

1. **Desain Default PKN STAN (Editorial Navy-Gold):** Clean `#FFFFFF` canvas, dual-tone Navy (`#002060`) + Gold (`#E5CE1A`) left accent bar, Cobalt (`#161794`) section kickers, thin horizontal-rule tables, zero drop shadows, 300 DPI charts synced to theme colors, and the PKN STAN seal header (`templates/assets/logo_pknstan.png`).
2. **Adaptasi Template Pilihan Sendiri ("Strict Clone & Upgrade"):** The student shares screenshots/PDF or places a reference `.pptx` in `templates/custom_pptx_reference/`. AGY extracts exact colors, fonts, aspect ratio, and motif placement via `scripts/inspect_pptx_design.py`, **clones the aesthetic faithfully**, and **upgrades readability** (font floors, WCAG contrast, concise layouts, anti-AI copy). Follow [`references/custom-design-adaptation.md`](./references/custom-design-adaptation.md).
3. **Link / Desain Canva Sendiri (`canva-magang-studio`):** The student shares a Canva URL (`canva.com/design/...` or `canva.link/...`). Load `.agents/skills/canva-magang-studio/SKILL.md` to edit live via Canva MCP/`@canva/cli`, or export `.pptx` to `templates/custom_pptx_reference/` and upgrade via Track 2 for precision tables and `verify_pptx.py` audit.

---

## 2. Non-Negotiable Craft & Quality Guardrails (All Tracks)

1. **100% Native Editable Objects (`scripts/pptx_kit.py`, `v1.6.2` Cross-Track Craft Floor):** Use `add_cover_slide`, `add_chrome`, `add_tint_band`, `add_dark_card`, `add_circle_num`, `add_arrow_right`, `add_arrow_down`, `add_kpi_stack`, `add_styled_table(..., highlight_rows=...)`, `add_closing_slide`, and `add_picture_fit(..., auto_trim=True, snap_bg_hex=theme.canvas_hex)` (uses `scripts/snap_canvas_bg.py` so zero box seams appear around illustrations). Never use fake `|` pipe tables, flat all-bold walls, raw ASCII math (`CO2`, `<=`, `>=`, `!=`), screenshots of tables, or images of body text (`verify_pptx.py` blocks/flags all four).
2. **Legible Typography Floor (Zero Tiny Print):**
   - Cover title: `25–30 pt` | Slide title: `20–24 pt` (`>= 18 pt` floor)
   - Section headings / sub-blocks: `12.5–15.0 pt`
   - Body / narrative / callouts: `11.5–13.5 pt` (`>= 11.0 pt` target; `10.0 pt` absolute floor)
   - Tables: `10.0–11.0 pt` (`>= 8.5 pt` absolute floor)
   - Sumber & Footer: `8.0–9.0 pt`
   - Substantive & complete: cover **Bab I–IV + Lampiran B1/B2** thoroughly across **10–14 slides** without leaving half-empty thin cards or overly compressed bullet stubs.
3. **Ban "AI Box-Spam" — Use Open Editorial Canvas & Varied Rhythm (`v5.2` Standard):**
   - Never wrap every bullet group in gray rounded boxes or repeat identical 3-card grids on consecutive slides.
   - Alternate cleanly using `scripts/build_magang_pptx.py` editorial layouts: **Split Cover (`cover`) -> Left-Ruled Open Narrative + Hero Illustration (`left_narrative`) -> Dark Anchor + Hairline Rows (`dark_left_items`) -> Layered Flowchart (`layered_flow`) -> Dual 300 DPI Charts + KPI Stack (`chart_kpi`) -> Minimalist Horizontal-Rule Table (`table`) -> 2x2 Top-Ruled Theory Grid (`grid_2x2`) -> 2-Column Open Numbered Circles (`circles_2col`) -> Editorial Closing (`closing`)**.
   - Prefer open white canvas (`#FFFFFF`) with thin left accent stripes (`0.05"`), hairline dividers (`#E2E8F0`), and clean editorial illustrations (`image-generator` auto-trimmed on pure white canvas), keeping at most ONE solid dark card where strong semantic contrast is needed.
4. **WCAG AA Contrast (>= 4.5:1) & Anti-AI Indonesian Prose:**
   - Dark-fill cards (`add_dark_card`) automatically render crisp white body text + high-contrast accent headers.
   - Zero em-dash (`—`), zero AI clichés, zero `saya/aku/kita/kami/Anda` on visible slide faces, natural spoken Indonesian **Speaker Notes** (`notes_slide`) on every slide, and 1-to-1 `[n]` <-> `Sumber:` traceability grounded in `03. Drafts/` (with **zero taxpayer/client PII**).
5. **Mandatory Multi-Gate Audit & Visual PNG QA Loop:**
   *(Respect `scripts/output_guard.py`: never overwrite an existing user-edited `.pptx` silently with `--force`; ask the student before replacing manual edits.)*
   Never hand a `.pptx` to the student until BOTH checks pass and every rendered slide PNG has been inspected:
   ```powershell
   python scripts/verify_pptx.py "04. Output/Paparan_Magang.pptx"
   python scripts/render_pptx_qa.py "04. Output/Paparan_Magang.pptx" --out-dir "04. Output/qa_preview"
   ```
   Inspect every `sl_01.png .. sl_NN.png` via `read_file` to catch any clipped box, overlapping chart label, or awkward density, fix in Python, and re-verify before handing over.

Read [`references/slide-blueprints.md`](./references/slide-blueprints.md) for the exact slide-by-slide outline.
