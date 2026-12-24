---
name: canva-magang-studio
description: Integrates Canva Official MCP (`https://mcp.canva.com/mcp`) and `@canva/cli` (`canva api`) into PKN STAN Laporan Magang presentation workflows (`Phase 4`). Supports editing a student's Canva URL directly or exporting Canva designs to PPTX with strict token-efficiency, WCAG contrast, layout variety, and zero AI slop.
license: Apache-2.0
---

# Canva Magang Studio (Official Canva + Token-Lean + Anti-Slop)

> **Apache-2.0 Modification Notice (Section 4(b)) & Trademark Disclaimer (Section 6):** Modified from [`canva-sdks/canva-skills`](https://github.com/canva-sdks/canva-skills) on **2026-12-24** to add internship presentation guardrails, token-lean workflow routing, and `canva-craft-playbook.md`. Original `LICENSE` and `NOTICE` are preserved inside this directory. This project is independent and **not affiliated with, endorsed by, or sponsored by Canva**.

Activate whenever the student wants to build or edit their **Paparan Magang** slides in Canva during **Phase 4**, or shares a Canva link (`canva.com/design/...`, `canva.link/...`) to populate, review, restyle, or export their internship presentation.

> **First-Try Craft Playbook (Mandatory):** Always read [`references/canva-craft-playbook.md`](./references/canva-craft-playbook.md) before editing any Canva slide (split bold/regular hierarchy, zero fake `|` pipe tables, real Unicode math `CO₂`/`≤`/`≥`/`≠`, `scripts/snap_canvas_bg.py` seamless illustration blending, `300 DPI` clip-free charts, and art-director thumbnail critic gate). Detailed official Canva MCP & CLI procedures live in `./references/` (`canva-agent-guide.md`, `canva-edit-design.md`, `canva-design-feedback.md`, `canva-brand-check.md`, `canva-cli.md`), read **strictly on demand** only when that step is executed so idle context overhead stays near zero.

---

## 1. Execution & Connectivity Routing (Graceful Fallback)

Check what is active in the current session before calling tools:
1. **Official Canva MCP (`https://mcp.canva.com/mcp`):** Look for exposed `canva:*` / `create-design` / `read-design` / `edit-design` tools.
2. **Official `@canva/cli` (`canva api`):** Check `canva --version` (requires Node v24 + npm v11) for low-token scripted exports, folder reads, asset uploads, or `--dry-run` checks without MCP roundtrips. Read `references/canva-cli.md` when using CLI commands.
3. **Zero-MCP / Offline Fallback:** If neither Canva MCP nor signed-in `@canva/cli` is available, build the editable `.pptx` directly via `scripts/build_magang_pptx.py` into `04. Output/Paparan_Magang.pptx` (or guide the student in plain Bahasa Indonesia to download their Canva deck as `.pptx` so it can be edited locally). Never fail silently or pretend a Canva tool ran.

---

## 2. Grounding & Workflow for Internship Slides

1. **Direct Live Canva Edit (When Student Wants Final Deck in Canva):**
   - Load `references/canva-edit-design.md` (and `references/canva-brand-check.md` if Brand Kit applies).
   - Resolve the student's shared link (`resolve-shortlink` or extract `D...` ID) once and **cache `design_id` for the entire session**.
   - Ground 100% of slide text, statistics, CPMK links, and citations in `03. Drafts/` and `magang_config.json` (zero fabricated figures and zero confidential taxpayer/client PII).
   - Upload verified charts/diagrams (`03. Drafts/assets/`) as assets and embed them cleanly instead of generic Canva stock shapes.
   - Apply the **Anti-AI-Slop Standards (Section 4)**, review rendered page thumbnails via `read-design` (`references/canva-design-feedback.md`), fix any alignment/clipping/contrast flaws, and offer a backup `.pptx` / `.pdf` export into `04. Output/`.
2. **Offline / Editable PPTX Fallback:**
   - If Canva tools are unavailable or the student prefers PowerPoint, use `magang-pptx-builder` (`scripts/build_magang_pptx.py`) to output `04. Output/Paparan_Magang.pptx`.

---

## 3. Token-Efficiency Discipline (Mandatory)

- **Cache Session IDs:** Store `design_id`, `brand_template_id`, and `folder_id` once resolved; never call `search-designs` or `list-brand-kits` repeatedly for the same object.
- **Targeted Page Reads:** When editing specific slides, fetch `read-design` thumbnails only for the pages touched, not full-deck metadata on every minor edit.
- **Bounded Async Polling:** For async jobs (`get-create-design-async-job`, `export-design`), wait deliberately and cap retries (`<= 5` polls). Never loop tight polling calls that burn tokens.
- **CLI Over Chatty Loops:** Prefer `canva api` (`@canva/cli`) for batch exports, folder listings, or `--dry-run` validation when visual MCP editing is unnecessary.

---

## 4. Non-Negotiable Anti-AI-Slop Standards for Canva Slides

Whether editing live in Canva or bridging to PPTX, **never output generic AI slide slop**:
- **Anti-Slop Indonesian Copy:** Polish headlines, bullets, and Speaker Notes with `.agents/skills/humanizer-indonesia/SKILL.md` (`voice-penulis-id.md`). Zero em-dashes (`—`), zero first/second-person pronouns (`saya`, `aku`, `kita`, `kami`, `Anda`) on visible slide faces, zero hollow hype buzzwords (*revolusioner*, *holistik*, *sinergitas*, *di tengah era*, *tak terbantahkan*, *game-changer*, *seamless*), and inline citations mapped to `Sumber:`.
- **Legible Typography Floor:** Body/bullet text **>= `10.5 pt`** (`10.0 pt` absolute minimum); push dense econometric/census appendices to backup `Lampiran` slides rather than shrinking text.
- **WCAG Contrast (>= 4.5:1):** Never leave pale yellow/pastel text on white backgrounds or dark text on dark cards.
- **Anti-Monotony Layout Rhythm:** Never repeat identical 3-card or 3-column grids on consecutive slides. Alternate cleanly between split cover, chart + KPI column, vector diagram, minimalist table, and dark/tinted callouts.
- **Mandatory Visual QA:** Inspect rendered Canva thumbnails (or `render_pptx_qa.py` PNGs if exported to `.pptx`) before reporting completion.
