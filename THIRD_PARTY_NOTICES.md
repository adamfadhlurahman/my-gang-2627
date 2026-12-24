# Third-Party Notices & Attributions

The **AGY Magang Starter Kit** combines original internship documentation, form-generation, and report-building workflows (`KEP-276/PKN/2025`) with permissive open-source agent skills licensed under **MIT**, **Apache License 2.0**, and **CC0 1.0 Universal**.

---

## 1. Original Starter Kit Components

* `AGENTS.md`, `CLAUDE.md`, `GEMINI.md`, `README.md`, `PROJECT_STATUS.md`, `.gitignore`, `LICENSE`
* `.agents/rules/magang-guard.md` & `.agents/AGENT_POLICY.md`
* `.agents/skills/magang-autopilot/`, `.agents/skills/pkn-stan-magang-writer/`, `.agents/skills/magang-pptx-builder/`
* `scripts/` (`build_magang_docx.py`, `build_forms_docx.py`, `output_guard.py`, `verify_magang_docx.py`, `update_word_fields.py`, `cpmk_rpl_mapper.py`, `cpmk_catalog.json`, `audit_manuscript.py`, `build_magang_pptx.py`, `pptx_kit.py`, `inspect_pptx_design.py`, `verify_pptx.py`, `render_pptx_qa.py`, `generate_org_chart.py`, `search_papers.py`, `build_zotero_map.py`, `generate_citation_specs.py`, `setup_check.py`, `setup.ps1`, `setup.sh`)
* `magang_config.example.json`, `02. Logbook & Konsultasi/*.example.json`, `templates/assets/logo_pknstan.png`

---

## 2. Third-Party Open-Source Skills

### A. Humanizer Indonesia (`humanizer-indonesia`)
* **Author / Copyright Holder:** Pribadi Mumpuni Adhi (`@adhiprib`)
* **Upstream Repository:** <https://github.com/adhiprib/humanizer-indonesia>
* **License:** **MIT License** — Copyright (c) 2026 Pribadi Mumpuni Adhi
* **Location in This Repo:** `.agents/skills/humanizer-indonesia/` (original `LICENSE` file preserved inside)
* **Role:** Indonesian prose refinement, AI-tell detection, author-voice calibration, and sentence-rhythm profiling.

### B. AI Research Skills (`ai-research-skills`)
* **Author / Copyright Holder:** Wenyu Chiou (`@WenyuChiou`)
* **Upstream Repository:** <https://github.com/WenyuChiou/ai-research-skills>
* **License:** **MIT License** — Copyright (c) 2026 Wenyu Chiou
* **Location in This Repo:**
  * `.agents/skills/academic-writing-skills/` (paragraph contracts, top-down/bottom-up coherence, chapter-closure checks)
  * `.agents/skills/paper-summarize/` (evidence-located summary of regulations, reports, and supporting papers)
  * `.agents/skills/paper-review/` (critical review of Bab III case analysis and recommendations)
  * `.agents/skills/research-hub/references/` (`research-protocol.md` and `source-claim-audit.md` evidence contracts)
  * `.agents/skills/gap-to-topic/` (topic & research-gap vetting before committing)
  * `.agents/skills/research-design-helper/` (structured 5-segment study & hypothesis framing)
* **Compliance Note:** Original MIT `LICENSE` files are preserved inside every directory above.

### C. EconAgentSkills (`EconAgentSkills`) — Literature & Econometrics Suite
* **Author / Copyright Holder:** Jonas Weinert (`@JonasWeinert`) and contributors
* **Upstream Repository:** <https://github.com/JonasWeinert/EconAgentSkills>
* **License:** **CC0 1.0 Universal (Public Domain Dedication)**
* **Location in This Repo:** `.agents/skills/lit-review-assistant/`, `.agents/skills/working-with-data/`, `.agents/skills/python-panel-data/`, `.agents/skills/r-econometrics/`, `.agents/skills/stata-regression/`, and `.agents/skills/econ-visualization/` (original `LICENSE` preserved inside each directory).

### D. Canva Skills (`canva-sdks/canva-skills`)
* **Author / Copyright Holder:** Canva
* **Upstream Repository:** <https://github.com/canva-sdks/canva-skills>
* **License:** **Apache License 2.0** — Copyright Canva
* **Location in This Repo:** `.agents/skills/canva-magang-studio/` (original Apache-2.0 `LICENSE` and `NOTICE` preserved inside).

## External PDF Dependencies (Installed via pip, Not Bundled)
- `pdfplumber` (MIT License) for structured Markdown table extraction.
- `pypdf` (BSD-3-Clause License) as pure-Python fallback.
- `pymupdf` & optional `pymupdf4llm` (AGPL-3.0, Artifex Software) listed separately in `requirements-agpl-optional.txt` and invoked strictly as optional external user-installed Python packages (no AGPL source code is copied or vendored in this MIT repository).
