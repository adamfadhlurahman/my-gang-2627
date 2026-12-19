# Canva First-Try Craft Playbook (Template-Agnostic)

Apply every rule below on the **first pass** whenever editing a student's Canva deck (`Sub-Path 3A`), regardless of the template's color palette, theme, or study program. These rules preserve the student's chosen visual style while preventing amateur execution flaws.

---

## 1. Real Typography Hierarchy (Never Flat Bold)

Canva MCP `format_text` applies formatting to the **entire** text element (not partial character ranges).

- **Split headings from body text:** Never put a bold card title, label, or KPI heading inside the same text box as its description or bullets.
  - Element A (Heading / Kicker): `bold`, primary or accent color, clear vertical margin below.
  - Element B (Body / Description): `regular`, dark neutral or muted slate, relaxed line height.
- **Be honest about `font_family`:** Some Canva MCP `format_text` schemas do not expose `font_family`. Match the template's sizes, weights, colors, and alignment faithfully, and let the student know they can swap the deck's font in Canva UI in ~10 seconds (or switch to **Sub-Path 3B / Track 2 `.pptx`** when exact font locking is required).
- **Legible floor:** Body/bullet `>= 10.5 pt` (`10.0 pt` hard floor); keep kickers/badges wide enough so short labels never wrap awkwardly onto two lines.

---

## 2. Native Aligned Tables & KPI Strips (Zero Fake `|` Pipes)

Never simulate tables, matrices, or KPI bars with ASCII pipe characters (`|`), tabs, or padded spaces inside one text box.

- **Real pixel-aligned columns:**
  1. Draw a solid header row rectangle with separate aligned column-header text boxes.
  2. Draw alternating subtle zebra row fills (use a light tint of the template's accent/primary color to highlight the key row, e.g., pivot year or baseline model).
  3. Place one aligned text element per column cell with shared `left` offsets, shared `width`, and consistent horizontal padding (`12–16 px` on a `1920x1080` canvas).
  4. Use thin vertical hairline rectangles (`1–2 px`) for multi-column KPI strips instead of `|` characters.

---

## 3. Clean Unicode Math & Subscripts (Zero ASCII Math)

Never paste raw programming or ASCII notation onto visible slide faces.

- Use real Unicode characters inside Canva text boxes:
  - Chemistry & exponents: `CO₂e`, `R²`, `m²`
  - Operators & relations: `×`, `−`, `÷`, `≤`, `≥`, `≠`, `≈`, `→`
  - Greek & summation: `Σ`, `α`, `β`, `γ`, `Δ`, `τ`, `φ`, `σ`, `μ`
  - Clean subscripts: `DPPᵥ,ᵧ`, `I*ᵥ,ᵧ`, `J₀` (or clear plain-text labels if a glyph lacks support in the active Canva font; check visually in the thumbnail!).

---

## 4. Seamless Editorial Illustrations (Zero Box Seams)

When generating spot/hero illustrations (e.g., via `image-generator` or Canva image tools) for a tinted or white slide canvas:

1. Prompt for a flat editorial illustration on a **solid flat background matching the target slide's exact hex** (e.g., `#edf6f9` or `#ffffff`), with zero borders, frames, or drop shadows.
2. Before uploading, **snap exterior near-background pixels** to the exact slide hex (preserving interior white/tinted details inside objects via edge-seeded flood fill):
   ```powershell
   python scripts/snap_canvas_bg.py --input raw_illus.png --output illus_seamless.png --hex "#edf6f9" --tolerance 22
   ```
   *(Pass `--transparent` instead of `--hex` if placing the illustration across multi-color gradients.)*
3. Inspect the slide thumbnail afterward to confirm zero faint rectangular edge seam.

---

## 5. Chart Theme Sync (`300 DPI` Matplotlib Guardrails)

Charts embedded on Canva slides must look native to the student's template, not dropped in from a generic spreadsheet:

- **Disable Matplotlib math-mode parsing for currency/text:** Always set `plt.rcParams["text.parse_math"] = False` so pairs of `$` (e.g., `US$18–32` and `US$185`) never trigger accidental LaTeX italics or parser errors.
- **Palette & canvas match:** Set figure/axes facecolor to the exact slide background hex (or transparent), remove top/right spines, and reuse the template's primary/accent/muted hex tokens.
- **Zero clipping & collision:**
  - Place long titles/footnotes with `fig.text(...)` instead of clipped axes titles.
  - Widen `xlim`/`ylim` generously so end-point labels stay inside the frame.
  - Push legends clear of plotted lines/bars (`bbox_to_anchor` below/above plot area).
  - Add a subtle matching-color halo (`bbox=dict(facecolor=canvas, edgecolor="none", pad=1.5)`) behind data labels sitting near lines or bars.
  - Export at `300 DPI`.

---

## 6. Reliable Local Upload (`create-upload-url`)

When using Canva MCP `create-upload-url` to upload local PNG charts or illustrations, Python's `urllib` can occasionally receive HTTP `403` from pre-signed upload endpoints.

- Upload binary PNGs reliably with `curl.exe` (Windows) or `curl` (macOS/Linux):
  ```powershell
  curl.exe -sS -X POST -H "Content-Type: application/octet-stream" --data-binary "@path/to/asset.png" "<upload_url>"
  ```
- Confirm HTTP `201` and extract the returned `mediaId`, then insert it into the slide. Avoid leaving superseded placeholder media orphaned on the slide.

---

## 7. Art-Director Critic Gate (Mandatory Before Preview & Commit)

Never present the very first draft directly to the user for commit. After staging edits inside a transaction with `finalize: "keep_open"`, inspect the rendered **thumbnail of every modified page** and grade it strictly as both a **thesis examiner** and a **design critic**:

| Check | Pass Criteria |
|---|---|
| **1-Second Hierarchy** | Bold title/kicker clearly outranks regular muted body; zero flat-bold walls of text. |
| **Tables & KPI Bars** | Zero fake `|` pipe tables; crisp aligned columns, zebra striping, balanced row height. |
| **Math & Labels** | Real Unicode math (`CO₂e`, `×`, `−`, `Σ`, `α`); zero wrapped kickers or truncated headings. |
| **Overlap & Spacing** | Zero accent bars crossing titles, zero text touching illustration edges, generous margins. |
| **Visual Integration** | Zero faint rectangular seams around illustrations; zero clipped chart titles/legends/footnotes. |
| **Contrast & Rhythm** | `>= 4.5:1` readable contrast everywhere; no 3+ identical card grids on consecutive slides. |
| **Data & Prose Integrity** | Every figure matches verified drafts/outputs; zero em-dashes (`—`), zero AI clichés, zero `saya/aku/kita/kami/Anda` on slide faces. |

Fix every defect found **inside the same open transaction**, re-read the affected thumbnails to verify, then show the preview and ask explicit user confirmation before sending `finalize: "commit"` (in a separate call with no `operations`).
