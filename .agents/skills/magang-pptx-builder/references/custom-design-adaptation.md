# Custom Design Adaptation Protocol ("Strict Clone & Upgrade")

Use this guide whenever a student selects **Track 2 (Adaptasi Template Pilihan Sendiri)** in Phase 4 instead of the Default PKN STAN Editorial Navy-Gold design.

---

## Step 1 — Deterministic Visual & Structural Extraction (Zero Guessing)

### Case A · Student Provided a Reference `.pptx` File
Ask the student to place the file inside `templates/custom_pptx_reference/` (or note its path), then run:
```powershell
python scripts/inspect_pptx_design.py "templates/custom_pptx_reference/<ref.pptx>" --out "04. Output/design_spec.json" --render-dir "04. Output/qa_preview/ref"
```
Then **inspect both**:
1. `04. Output/design_spec.json` (`slide_w_in`, `slide_h_in`, `canvas`, `primary`, `secondary`, `accent`, `surface_soft`, `font_head`, `font_body`, `accent_bar_style`, `rounded_cards`).
2. Every rendered reference image in `04. Output/qa_preview/ref/sl_*.png` using `read_file` so subtle visual motifs (border thickness, header stripe geometry, badge corners, whitespace rhythm) are cloned accurately without hallucination.

### Case B · Student Provided Screenshots, Canva Exports, or PDF Slides
1. Inspect every image/PDF page directly using `read_file` (or render PDF pages via `pymupdf` into `04. Output/qa_preview/ref/` first).
2. Manually record exact observed hex colors, aspect ratio, `accent_bar_style` (`left_split` / `top_band` / `minimal`), card corner style (`rounded_cards: true|false`), and font pairing into `04. Output/design_spec.json`.

---

## Step 2 — Mandatory "Clone & Upgrade" Guardrails

Even when cloning a custom template, **never blindly copy flaws from a messy reference deck**. Always enforce these 5 strict upgrades cleanly via `ThemeTokens.from_json("04. Output/design_spec.json")`:

1. **Legibility Font Upgrade:**
   - If the reference deck used cramped `7–9 pt` body text, `pptx_kit.py` + `verify_pptx.py` enforce **`>= 10.0 pt` body / `>= 8.5 pt` tables / `>= 18.0 pt` titles**. Split dense content cleanly or push full matrices to `Lampiran B1/B2`.
2. **Contrast Repair:**
   - Compute luminance with `theme.contrast_pair(...)` so dark cards always receive crisp white text + WCAG highlights, while light shapes receive dark ink text.
3. **100% Native Editable Objects:**
   - Rebuild every card, badge, chart frame, arrow diagram, and horizontal-rule table using native `pptx_kit.py` primitives while preserving the visual grammar of the reference.
4. **Synced Data Charts & Indonesian Decimal Standard:**
   - Call `configure_matplotlib_theme(theme)` so newly generated `300 DPI` charts adopt the custom `primary`, `secondary`, `accent`, and `canvas` colors with Indonesian comma decimals (`26,13%`).
5. **Non-Negotiable Academic & Anti-AI Hygiene:**
   - Apply `humanizer-indonesia`, zero em-dash (`—`), zero taxpayer/client PII, 1-to-1 `[n]` <-> `Sumber:` parity, oral Indonesian Speaker Notes, `verify_pptx.py` (`exit 0`), and `render_pptx_qa.py` PNG inspection.
